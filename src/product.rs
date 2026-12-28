use crate::book::World;
use crate::json::Json;
use crate::ole::{Kind, Module};
use crate::parse::{Program, Sort};
use crate::run::Vm;
use crate::value::Val;
use std::path::PathBuf;

pub const SPEC: &str = "Macrorun runs a supported subset of VBA and the Excel object model locally.
Inputs: .xlsx and .xlsm workbooks, or standalone .bas source.
Outputs: .xlsx without VBA by default, or .xlsm with VBA explicitly retained.
Supported areas include procedures, arrays, classes, about 390 worksheet functions with
LET, LAMBDA and results that fill several cells (Formula2),
cell/range operations, formatting, worksheet management, and table operations.
Check reports parser diagnostics, and under safety what the macros could do to a computer in Excel:
start programs, download, write files, change macros, hide text, and what runs by itself. It is no virus scan. The runtime can reject additional operations.
The runtime does not start processes, call external COM servers, or use the network.
Only the native CLI can opt into macro file operations with --files.
Dry-run reports every cell, formula, format, name, sheet and file that a macro changes, and writes nothing.
Files that a macro writes are stored together after it has finished, or not at all.
Each run has an instruction limit. The browser runs VBA in a worker.
";

pub struct WorkbookInput<'a> {
    pub name: &'a str,
    pub bytes: &'a [u8],
}

pub struct Workbook {
    world: World,
    book: usize,
    is_source: bool,
}

pub struct Limits {
    pub steps: u64,
    pub answers: Vec<String>,
    pub files: Option<PathBuf>,
    #[cfg(not(target_arch = "wasm32"))]
    pub timeout: std::time::Duration,
}

impl Default for Limits {
    fn default() -> Self {
        Self {
            steps: 2_000_000,
            answers: Vec::new(),
            files: None,
            #[cfg(not(target_arch = "wasm32"))]
            timeout: std::time::Duration::from_secs(10),
        }
    }
}

pub struct Outcome {
    pub value: String,
    pub log: Vec<String>,
    pub notes: Vec<String>,
    pub bytes: Vec<u8>,
    /// What is different from the workbook that was opened, if that was asked for.
    pub changes: Option<Json>,
    files: crate::files::Files,
}

pub(crate) fn strings(values: impl IntoIterator<Item = String>) -> Json {
    Json::List(values.into_iter().map(Json::Str).collect())
}

impl Outcome {
    pub fn json(&self) -> Json {
        let mut all = vec![
            ("value".into(), Json::Str(self.value.clone())),
            ("log".into(), strings(self.log.iter().cloned())),
            ("notes".into(), strings(self.notes.iter().cloned())),
        ];
        all.extend(self.changes.clone().map(|c| ("changes".into(), c)));
        Json::Map(all)
    }

    /// Stores the files that the macro wrote, and the workbook as a new file. Either all of them are stored or none.
    pub fn commit(&mut self, output: Option<&std::path::Path>) -> Result<(), String> {
        self.files.commit(output.map(|p| (p, &self.bytes[..])))
    }
}

pub fn source_module(input: WorkbookInput<'_>) -> Result<Module, String> {
    let name = input.name.rsplit(['/', '\\']).next().unwrap_or(input.name);
    let stem = name.rsplit_once('.').map_or(name, |(stem, _)| stem);
    let valid_name = |s: &str| {
        s.len() <= 31
            && s.starts_with(|c: char| c.is_ascii_alphabetic())
            && s.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'_')
    };
    if input.bytes.contains(&0) {
        return Err("Save the VBA source as UTF-8 or Windows-1252 text.".into());
    }
    let code = std::str::from_utf8(input.bytes).map_or_else(
        |_| input.bytes.iter().copied().map(crate::vba::ansi).collect(),
        |text| text.trim_start_matches('\u{feff}').to_owned(),
    );
    let name = code
        .lines()
        .find_map(|line| {
            let (key, value) = line.trim().split_once('=')?;
            key.trim()
                .eq_ignore_ascii_case("Attribute VB_Name")
                .then(|| value.trim().strip_prefix('"')?.strip_suffix('"'))
                .flatten()
        })
        .unwrap_or(if valid_name(stem) { stem } else { "Module1" });
    if !valid_name(name) {
        return Err(format!("Invalid VBA module name: {name}"));
    }
    Ok(Module {
        name: name.to_owned(),
        kind: Kind::Module,
        code,
    })
}

impl Workbook {
    pub fn open(input: WorkbookInput<'_>) -> Result<Self, String> {
        let name = input.name.rsplit(['/', '\\']).next().unwrap_or(input.name);
        let mut world = World::default();
        let is_source = name
            .rsplit_once('.')
            .is_some_and(|(_, ext)| ext.eq_ignore_ascii_case("bas"));
        let book = if is_source {
            let module = source_module(input)?;
            let book = world.blank(name);
            world.books[book].mods.push(module);
            book
        } else {
            world.open(input.bytes, name)?
        };
        Ok(Self {
            world,
            book,
            is_source,
        })
    }

    pub fn pack(modules: Vec<Module>) -> Result<Vec<u8>, String> {
        if modules.is_empty() {
            return Err("Provide at least one .bas file.".into());
        }
        let mut seen = std::collections::HashSet::new();
        for module in &modules {
            if !seen.insert(module.name.to_ascii_lowercase()) {
                return Err(format!("Duplicate VBA module name: {}", module.name));
            }
        }
        check_project_encoding(&modules)?;
        crate::parse::compile(&modules).map_err(compile_error)?;
        let mut world = World::default();
        let book = world.blank("macros.xlsm");
        world.set_modules(book, modules);
        Ok(world.save(book, true))
    }

    fn compile(&self) -> Result<Program, String> {
        crate::parse::compile(&self.world.books[self.book].mods).map_err(compile_error)
    }

    pub fn inspect(&self) -> Result<Json, String> {
        let program = self.compile()?;
        let macros = strings(
            program
                .procs
                .iter()
                .filter(|proc| {
                    let unit = &program.units[proc.module];
                    unit.kind == Some(Kind::Module)
                        && !proc.private
                        && matches!(proc.sort, Sort::Sub | Sort::Function)
                })
                .map(|proc| format!("{}.{}", program.units[proc.module].name, proc.name)),
        );
        let diagnostics = strings(
            program
                .unknown
                .into_iter()
                .map(|(module, line, message)| format!("{module}:{line}: {message}")),
        );
        Ok(Json::Map(vec![
            ("macros".into(), macros),
            ("diagnostics".into(), diagnostics),
            (
                "safety".into(),
                crate::risk::report(
                    &self.world.books[self.book].mods,
                    self.world.books[self.book].parts(),
                ),
            ),
        ]))
    }

    /// Runs a macro, and then stores the files that it wrote.
    pub fn run(
        self,
        name: &str,
        arguments: &[String],
        limits: Limits,
        keep_macros: bool,
    ) -> Result<Outcome, String> {
        let mut outcome = self.rehearse(name, arguments, limits, keep_macros, None)?;
        outcome.commit(None)?;
        Ok(outcome)
    }

    /// Runs a macro and leaves everything on the disk as it is until `Outcome::commit`.
    /// With `details` the outcome says what changed, with up to that many single cells of each sheet.
    pub fn rehearse(
        mut self,
        name: &str,
        arguments: &[String],
        limits: Limits,
        keep_macros: bool,
        details: Option<usize>,
    ) -> Result<Outcome, String> {
        let program = self.compile()?;
        if self.is_source && keep_macros {
            let modules = std::mem::take(&mut self.world.books[self.book].mods);
            check_project_encoding(&modules)?;
            self.world.set_modules(self.book, modules);
        }
        if details.is_some() {
            self.world.before = Some(Box::new(crate::change::Before::new(&self.world, self.book)));
        }
        let mut vm = Vm::new(self.world, self.book, program);
        vm.limit = limits.steps;
        vm.answers.extend(limits.answers);
        #[cfg(not(target_arch = "wasm32"))]
        {
            vm.until = std::time::Instant::now().checked_add(limits.timeout);
            vm.dir = limits
                .files
                .map(|path| {
                    let path = path
                        .canonicalize()
                        .map_err(|e| format!("Cannot open {}: {e}", path.display()))?;
                    if !path.is_dir() {
                        return Err(format!("{} is not a folder", path.display()));
                    }
                    Ok(path)
                })
                .transpose()?;
        }
        let result = vm.start(
            name,
            arguments
                .iter()
                .map(|input| Val::from(input.as_str()))
                .collect(),
        );
        let value = result.map_err(|error| {
            let (code, message) = *error.0;
            let location = vm
                .trace
                .as_ref()
                .map_or_else(String::new, |(module, line)| format!("{module}:{line}: "));
            if code < 0 {
                format!("{location}{message}")
            } else {
                format!("{location}VBA error {code}: {message}")
            }
        })?;
        crate::calc::all(&mut vm);
        vm.tick().map_err(String::from)?;
        let value = if matches!(value, Val::Empty) {
            String::new()
        } else {
            value
                .text()
                .map_or_else(|_| value.type_name(), |text| text.to_string())
        };
        let bytes = vm.w.save(self.book, keep_macros);
        let changes = vm.w.before.take().zip(details).map(|(b, n)| {
            let mut report = b.report(&vm.w, n);
            let files = vm.disk.changes().into_iter().map(|(what, path)| {
                let inside = vm.dir.as_ref().and_then(|d| path.strip_prefix(d).ok()).unwrap_or(path);
                Json::Map(vec![("action".into(), Json::Str(what.into())), ("path".into(), Json::Str(inside.display().to_string().replace('\\', "/")))])
            }).collect::<Vec<_>>();
            if let (Json::Map(all), false) = (&mut report, files.is_empty()) {
                all.push(("files".into(), Json::List(files)));
            }
            report
        });
        Ok(Outcome {
            value,
            log: vm.out,
            notes: vm.notes,
            bytes,
            changes,
            files: vm.disk,
        })
    }
}

fn check_project_encoding(modules: &[Module]) -> Result<(), String> {
    for module in modules {
        if module
            .code
            .chars()
            .any(|ch| crate::vba::ansi(crate::vba::to_ansi(ch)) != ch)
        {
            return Err(format!(
                "{} includes characters outside Windows-1252. Run it as .bas and save the result as .xlsx.",
                module.name,
            ));
        }
        if !crate::ole::packs(module) {
            return Err(format!(
                "{} holds long random text, such as encoded data, that Excel cannot load from a packed workbook. Run it as .bas and save the result as .xlsx.",
                module.name,
            ));
        }
    }
    Ok(())
}

fn compile_error((module, line, message): (String, u32, String)) -> String {
    format!("{module}:{line}: {message}")
}
