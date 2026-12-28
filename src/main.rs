use macrorun::http::Reply;
use macrorun::json::Json;
use macrorun::mcp::Content;
use macrorun::{Limits, SPEC, Workbook, WorkbookInput, source_module};
use std::path::{Path, PathBuf};

const HELP: &str = "Usage:
  macrorun [--code] INPUT MACRO [ARG ...] [-o OUTPUT] [--json]
           [--answer TEXT] [--steps N] [--files FOLDER]
           [--dry-run | --changes] [--details N]
  macrorun list INPUT
  macrorun check INPUT
  macrorun pack SOURCE.bas [SOURCE.bas ...] -o OUTPUT.xlsm
  macrorun serve [PORT]
  macrorun mcp
  macrorun spec

INPUT is an .xlsm workbook or .bas source. Pack creates a new .xlsm.
Use -o to save a new .xlsx, or .xlsm to preserve the input's VBA.
--dry-run lists every cell, formula, format, name, sheet and file that the macro
changes, and writes nothing. --changes lists them too, and saves as usual.
--details sets how many single cells it lists for each sheet, normally 100.
Arguments after -- are passed to the macro as strings even if they start with --.
";

const TOOLS: &str = r#"[
  {"name":"inspect","description":"List macros and parser diagnostics for a workbook or BAS file in the current workspace, and in `safety` what its code could do in Excel: start by itself, run programs, touch files or the network. Runs nothing.","inputSchema":{"type":"object","properties":{"path":{"type":"string"}},"required":["path"]}},
  {"name":"run","description":"Run a named macro with file access disabled. Optionally save to a new .xlsx file in the current workspace. With dry_run it saves nothing and returns every cell, formula, format, name and sheet that the macro changes.","inputSchema":{"type":"object","properties":{"path":{"type":"string"},"macro":{"type":"string"},"arguments":{"type":"array","items":{"type":"string"}},"output":{"type":"string"},"dry_run":{"type":"boolean"},"details":{"type":"integer","description":"How many single cells of each sheet a dry run lists; 50 if left out. The changed ranges are always complete."}},"required":["path","macro"]}},
  {"name":"spec","description":"Read the supported operations and limits.","inputSchema":{"type":"object","properties":{}}}
]"#;

fn main() -> std::process::ExitCode {
    match entry() {
        Ok(code) => code.into(),
        Err(message) => {
            eprintln!("macrorun: {message}");
            2.into()
        }
    }
}

fn entry() -> Result<u8, String> {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let strings: Vec<&str> = args.iter().map(String::as_str).collect();
    match strings.as_slice() {
        [] | ["--help" | "-h"] => print!("{HELP}"),
        ["--version" | "-V"] => println!("macrorun {}", env!("CARGO_PKG_VERSION")),
        ["spec"] => print!("{SPEC}"),
        ["mcp"] => {
            let root = std::env::current_dir()
                .and_then(|path| path.canonicalize())
                .map_err(|e| e.to_string())?;
            macrorun::mcp::serve(
                "macrorun",
                "Run Excel macros in a local Rust runtime.",
                TOOLS,
                |name, args| mcp_call(&root, name, args),
            );
        }
        ["serve"] | ["serve", _] => {
            let port = match strings.get(1) {
                Some(port) => port
                    .parse::<u16>()
                    .map_err(|_| "Enter a port from 0 to 65535.")?,
                None => 8093,
            };
            macrorun::http::serve(&format!("127.0.0.1:{port}"), serve)
                .map_err(|e| e.to_string())?;
        }
        ["list" | "--list" | "check", path] => {
            let report = read_workbook(Path::new(path))?.inspect()?;
            if strings[0] == "check" {
                println!("{report}");
                return Ok(u8::from(!report.get("diagnostics").list().is_empty()));
            }
            for name in report.get("macros").list().iter().filter_map(Json::str) {
                println!("{name}");
            }
        }
        ["pack", rest @ ..] => pack(rest)?,
        ["list" | "--list" | "check" | "serve" | "spec" | "mcp", ..] => return Err(HELP.into()),
        ["--code", rest @ ..] => run(rest)?,
        rest => run(rest)?,
    }
    Ok(0)
}

fn read(path: &Path) -> Result<Vec<u8>, String> {
    std::fs::read(path).map_err(|e| format!("Cannot read {}: {e}", path.display()))
}

fn read_workbook(path: &Path) -> Result<Workbook, String> {
    let name = path
        .file_name()
        .and_then(|s| s.to_str())
        .ok_or("Enter a valid input filename.")?;
    Workbook::open(WorkbookInput {
        name,
        bytes: &read(path)?,
    })
}

fn extension(path: &Path, expected: &str) -> bool {
    path.extension()
        .and_then(|ext| ext.to_str())
        .is_some_and(|ext| ext.eq_ignore_ascii_case(expected))
}

fn pack(args: &[&str]) -> Result<(), String> {
    let [sources @ .., "-o", output] = args else {
        return Err(HELP.into());
    };
    let output = Path::new(output);
    if !extension(output, "xlsm") {
        return Err("Pack requires an .xlsm output filename.".into());
    }
    let mut modules = Vec::with_capacity(sources.len());
    for name in sources {
        let path = Path::new(name);
        if !extension(path, "bas") {
            return Err(format!("{} must be a .bas source file.", path.display()));
        }
        modules.push(source_module(WorkbookInput {
            name,
            bytes: &read(path)?,
        })?);
    }
    macrorun::files::Files::default().commit(Some((output, &Workbook::pack(modules)?)))
}

fn run(args: &[&str]) -> Result<(), String> {
    let [path, name, rest @ ..] = args else {
        return Err(HELP.into());
    };
    let mut params = Vec::<String>::new();
    let mut limits = Limits::default();
    let mut output = None;
    let mut json = false;
    let (mut dry, mut changes, mut details) = (false, false, 100);
    let mut rest = rest.iter().copied();
    while let Some(arg) = rest.next() {
        match arg {
            "-o" | "--output" => {
                output = Some(PathBuf::from(
                    rest.next().ok_or("Enter an output filename.")?,
                ))
            }
            "--steps" => {
                limits.steps = rest
                    .next()
                    .and_then(|value| value.parse().ok())
                    .filter(|n| *n > 0)
                    .ok_or("Enter a positive step limit.")?;
            }
            "--answer" => limits
                .answers
                .push(rest.next().ok_or("Enter an InputBox answer.")?.into()),
            "--files" => {
                limits.files = Some(PathBuf::from(
                    rest.next().ok_or("Enter the folder to allow.")?,
                ))
            }
            "--json" => json = true,
            "--dry-run" => dry = true,
            "--changes" => changes = true,
            "--details" => {
                details = rest
                    .next()
                    .and_then(|value| value.parse().ok())
                    .ok_or("Enter how many cells to list.")?;
            }
            "--" => {
                params.extend(rest.map(String::from));
                break;
            }
            _ if arg.starts_with("--") => return Err(format!("Unknown option {arg}.")),
            _ => params.push(arg.into()),
        }
    }
    if dry && output.is_some() {
        return Err("A dry run saves nothing. Leave out -o, or use --changes to save and list the changes.".into());
    }
    let mut keep = false;
    if let Some(output) = &output {
        keep = extension(output, "xlsm");
        if !keep && !extension(output, "xlsx") {
            return Err("Use an .xlsx or .xlsm output filename.".into());
        }
        if output.exists() {
            return Err(format!(
                "{} already exists. Choose a new filename.",
                output.display()
            ));
        }
    }
    let path = PathBuf::from(path);
    let name = name.to_string();
    let details = (dry || changes).then_some(details);
    let report = worker(move || {
        let mut result = read_workbook(&path)?.rehearse(&name, &params, limits, keep, details)?;
        if !dry {
            result.commit(output.as_deref())?;
        }
        Ok(Report::from(result))
    })?;
    if json {
        println!("{}", report.json);
    } else {
        for line in report.log {
            println!("{line}");
        }
        if !report.value.is_empty() {
            println!("{}", report.value);
        }
        print!("{}", report.changes);
        for note in report.notes {
            eprintln!("{note}");
        }
    }
    Ok(())
}

/// What is left of an outcome outside its thread.
struct Report {
    json: Json,
    value: String,
    log: Vec<String>,
    notes: Vec<String>,
    changes: String,
}
impl From<macrorun::Outcome> for Report {
    fn from(o: macrorun::Outcome) -> Report {
        let changes = o.changes.as_ref().map_or_else(String::new, macrorun::change::text);
        Report { json: o.json(), value: o.value, log: o.log, notes: o.notes, changes }
    }
}

fn worker<T: Send + 'static>(
    action: impl FnOnce() -> Result<T, String> + Send + 'static,
) -> Result<T, String> {
    std::thread::Builder::new()
        .stack_size(32 * 1024 * 1024)
        .spawn(action)
        .map_err(|e| format!("Cannot start the macro runtime: {e}"))?
        .join()
        .map_err(|_| "The macro runtime stopped unexpectedly.")?
}

fn workspace_path(root: &Path, input: &str, new_file: bool) -> Result<PathBuf, String> {
    let requested = root.join(input);
    let path = if new_file {
        let name = requested.file_name().ok_or("Enter an output filename.")?;
        let parent = requested.parent().ok_or("Enter a valid output path.")?;
        parent.canonicalize().map(|path| path.join(name))
    } else {
        requested.canonicalize()
    }
    .map_err(|e| format!("Cannot resolve {input}: {e}"))?;
    if !path.starts_with(root)
        || path
            .strip_prefix(root)
            .is_ok_and(|path| path.to_string_lossy().contains(':'))
    {
        return Err("Choose a file inside the MCP server's current working directory.".into());
    }
    Ok(path)
}

fn mcp_call(root: &Path, name: &str, args: &Json) -> Result<Vec<Content>, String> {
    if name == "spec" {
        return Ok(vec![Content::Text(SPEC.into())]);
    }
    if !matches!(name, "inspect" | "run") {
        return Err(format!("Unknown tool {name}."));
    }
    let path = workspace_path(
        root,
        args.get("path").str().ok_or("Provide a path.")?,
        false,
    )?;
    if name == "inspect" {
        return Ok(vec![Content::Text(
            read_workbook(&path)?.inspect()?.to_string(),
        )]);
    }
    let name = args
        .get("macro")
        .str()
        .ok_or("Provide a macro name.")?
        .to_string();
    let params = match args.get("arguments") {
        Json::Null => Vec::new(),
        Json::List(items) => items
            .iter()
            .map(|value| value.str().map(String::from).ok_or("Use string arguments."))
            .collect::<Result<Vec<_>, _>>()?,
        _ => return Err("Provide arguments as a JSON array of strings.".into()),
    };
    let output = args
        .get("output")
        .str()
        .map(|p| workspace_path(root, p, true))
        .transpose()?;
    if output
        .as_ref()
        .is_some_and(|p| !extension(p, "xlsx") || p.exists())
    {
        return Err("Choose a new .xlsx output file.".into());
    }
    let dry = args.get("dry_run") == &Json::Bool(true);
    if dry && output.is_some() {
        return Err("A dry run saves nothing. Leave out the output.".into());
    }
    let details = dry.then(|| args.get("details").num().map_or(50, |n| n as usize));
    let report = worker(move || {
        let mut result =
            read_workbook(&path)?.rehearse(&name, &params, Limits::default(), false, details)?;
        if !dry {
            result.commit(output.as_deref())?;
        }
        Ok(result.json())
    })?;
    Ok(vec![Content::Text(report.to_string())])
}

fn serve(method: &str, path: &str, _: &[u8]) -> Reply {
    let (kind, body): (&str, &[u8]) = match (method, path) {
        ("GET", "/") => (
            "text/html; charset=utf-8",
            include_bytes!("../web/index.html"),
        ),
        ("GET", "/worker.js") => (
            "text/javascript; charset=utf-8",
            include_bytes!("../web/worker.js"),
        ),
        ("GET", "/macrorun.wasm") => ("application/wasm", include_bytes!("../web/macrorun.wasm")),
        ("GET", "/health") => return Reply::health(),
        ("GET", "/spec") => ("text/plain; charset=utf-8", SPEC.as_bytes()),
        _ => return Reply(404, "text/plain; charset=utf-8", b"Not found".to_vec()),
    };
    Reply(200, kind, body.to_vec())
}
