//! What a workbook's macros could do to a computer in Excel, read from their source. Nothing of it runs.

use crate::json::Json;
use crate::ole::{Kind, Module};

struct Sign {
    risk: &'static str,
    /// Any of these in a line of code, with its texts, in lower case.
    any: &'static [&'static str],
    means: &'static str,
}
const SIGNS: &[Sign] = &[
    Sign {
        risk: "starts-programs",
        any: &[
            "wscript.shell",
            "shell.application",
            "shellexecute",
            "powershell",
            "cmd.exe",
            "cmd /",
            "mshta",
            "rundll32",
            "regsvr32",
            "createprocess",
            "winmgmts:",
            "schedule.service",
        ],
        means: "It can start another program.",
    },
    Sign {
        risk: "downloads",
        any: &[
            "msxml2.xmlhttp",
            "msxml2.serverxmlhttp",
            "microsoft.xmlhttp",
            "winhttp",
            "urldownloadtofile",
            "internetexplorer.application",
            "bitsadmin",
            "certutil",
            "internetopen",
        ],
        means: "It can fetch something from the internet or send something there.",
    },
    Sign {
        risk: "changes-files",
        any: &[
            "adodb.stream",
            ".savetofile",
            ".deletefile",
            ".deletefolder",
            ".copyfile",
            ".movefile",
            ".createtextfile",
            ".opentextfile",
        ],
        means: "It can write, move or delete files.",
    },
    Sign {
        risk: "changes-registry",
        any: &[".regwrite", ".regdelete", "stdregprov", "regsetvalue"],
        means: "It can change settings of Windows.",
    },
    Sign {
        risk: "changes-macros",
        any: &[
            ".vbproject",
            ".vbcomponents",
            ".codemodule",
            ".addfromstring",
            ".addfromfile",
            ".insertlines",
            "accessvbom",
            "vbawarnings",
        ],
        means: "It can write new macros or change the protection against them.",
    },
    Sign {
        risk: "stays-on-computer",
        any: &[
            "xlstart",
            ".startuppath",
            ".alternatestartuppath",
            "currentversion\\run",
            "\\startup\\",
        ],
        means: "It can put itself where it starts again with Excel or Windows.",
    },
    Sign {
        risk: "sends-mail",
        any: &["outlook.application", ".sendmail", "cdo.message"],
        means: "It can send mail.",
    },
    Sign {
        risk: "injects-code",
        any: &[
            "virtualalloc",
            "writeprocessmemory",
            "rtlmovememory",
            "createremotethread",
            "createthread",
            "callwindowproc",
            "virtualprotect",
        ],
        means: "It can put machine code into memory and run it.",
    },
];
/// Statements, by the word that a line or a part of it starts with.
const WORDS: &[(&str, &str, &str)] = &[
    ("shell", "starts-programs", "It can start another program."),
    ("kill", "changes-files", "It can delete files."),
    ("rmdir", "changes-files", "It can delete folders."),
    ("filecopy", "changes-files", "It can copy files."),
    (
        "savesetting",
        "changes-registry",
        "It can change settings of Windows.",
    ),
    (
        "deletesetting",
        "changes-registry",
        "It can change settings of Windows.",
    ),
    (
        "executeexcel4macro",
        "runs-old-macros",
        "It runs an Excel 4 macro, which Macrorun does not look into.",
    ),
];
const EVENTS: &[&str] = &[
    "auto_open",
    "auto_close",
    "auto_exec",
    "autoexec",
    "auto_activate",
    "auto_deactivate",
];

/// The code of a line apart from its remark, and the same with nothing in its texts.
fn split(line: &str) -> (&str, String) {
    let (mut quoted, mut bare) = (false, String::new());
    for (i, c) in line.char_indices() {
        match c {
            '"' => {
                quoted = !quoted;
                bare.push(c);
            }
            '\'' if !quoted => return (&line[..i], bare),
            _ if quoted => {}
            c => bare.push(c),
        }
    }
    if bare.trim_start().starts_with("rem ") {
        ("", String::new())
    } else {
        (line, bare)
    }
}
/// Is the word in the line by itself, as a statement or a function?
fn has_word(line: &str, word: &str) -> bool {
    let part = |c: char| c.is_alphanumeric() || c == '_';
    line.match_indices(word).any(|(i, _)| {
        let (before, after) = (&line[..i], &line[i + word.len()..]);
        // Only two of them give a value.
        let gives = matches!(word, "shell" | "executeexcel4macro")
            && before.trim_end().ends_with(['=', '(', ',']);
        let own = gives
            || before.trim_end().ends_with(['.', ':'])
            || before.trim().is_empty()
            || ["then", "else", "call"]
                .iter()
                .any(|w| before.trim_end().ends_with(w));
        // Range.Shell or a variable named shell is not the statement.
        let object = before.ends_with('.')
            && !before.ends_with("vba.")
            && !before.ends_with("interaction.")
            && !before.ends_with("filesystem.")
            && !before.ends_with("application.");
        own && !object
            && !before.ends_with(part)
            && !after.starts_with(part)
            && !after
                .trim_start()
                .starts_with(['=', '.', '+', '-', '*', '/', '&', ')', ',', ':'])
            && !after.trim().is_empty()
    })
}
/// Long text that only a program reads.
fn encoded(line: &str) -> bool {
    line.split('"').skip(1).step_by(2).any(|t| {
        t.len() >= 120
            && !t.contains(' ')
            && t.bytes()
                .all(|b| b.is_ascii_alphanumeric() || b"+/=&,-".contains(&b))
    })
}

/// `parts`: the files in the workbook. `events`: whether procedures of sheets and the workbook start with what happens there.
pub fn report(mods: &[Module], parts: &[(String, Vec<u8>)]) -> Json {
    let str = |s: &str| Json::Str(s.into());
    let mut found: Vec<(&str, &str, String, String)> = vec![];
    let mut starts = vec![];
    for m in mods {
        let (mut whole, mut first) = (String::new(), 0);
        for (i, line) in m.code.lines().enumerate() {
            if whole.is_empty() {
                first = i + 1;
            }
            // A line goes on behind an underscore.
            if let Some(l) = line.trim_end().strip_suffix(" _") {
                whole += l;
                whole.push(' ');
                continue;
            }
            whole += line;
            let shown = std::mem::take(&mut whole);
            let low = shown.to_lowercase();
            let (code, bare) = split(&low);
            if code.trim().is_empty() || code.starts_with("attribute ") {
                continue;
            }
            let place = format!("{}:{first}", m.name);
            let words: Vec<&str> = bare.split([' ', '(']).filter(|w| !w.is_empty()).collect();
            if let Some(k) = words
                .iter()
                .take(3)
                .position(|w| *w == "sub" || *w == "function")
                && let Some(name) = words.get(k + 1)
                && !words[..k].contains(&"end")
                && !words[..k].contains(&"exit")
                && !words[..k].contains(&"declare")
            {
                let event = match m.kind {
                    Kind::Document => {
                        name.starts_with("workbook_")
                            || name.starts_with("worksheet_")
                            || name.starts_with("chart_")
                    }
                    Kind::Form => name.starts_with("userform_"),
                    Kind::Class => name.starts_with("class_"),
                    Kind::Module => false,
                };
                if EVENTS.contains(name)
                    || event && m.kind == Kind::Document
                    || m.kind == Kind::Module && matches!(*name, "workbook_open" | "document_open")
                {
                    starts.push(format!("{}.{}", m.name, original(&shown, name)));
                }
            }
            let mut add = |risk, means| {
                if !found.iter().any(|f| f.0 == risk && f.2 == place) {
                    found.push((
                        risk,
                        means,
                        place.clone(),
                        shown.trim().chars().take(160).collect(),
                    ));
                }
            };
            for s in SIGNS {
                if s.any.iter().any(|t| code.contains(t)) {
                    add(s.risk, s.means);
                }
            }
            let makes = [
                "dim", "private", "public", "static", "const", "redim", "global",
            ]
            .contains(&words[0]);
            for (w, risk, means) in WORDS.iter().filter(|_| !makes) {
                if has_word(&bare, w) {
                    add(risk, means);
                }
            }
            if words.iter().take(3).any(|w| *w == "declare") {
                add(
                    "calls-windows",
                    "It uses functions of Windows or of another library directly.",
                );
            } else if has_word(&bare, "open")
                && [" for output", " for append", " for binary", " for random"]
                    .iter()
                    .any(|t| bare.contains(t))
            {
                add("changes-files", "It can write files.");
            } else if bare.contains("createobject(") || bare.contains("getobject(") {
                let known = [
                    "scripting.dictionary",
                    "vbscript.regexp",
                    "system.collections.arraylist",
                    "scripting.filesystemobject",
                ]
                .iter()
                .any(|t| code.contains(t));
                let plain = found.iter().any(|f| f.2 == place);
                if !known && !plain {
                    found.push((
                        "uses-other-programs",
                        "It works with a component outside of Excel.",
                        place.clone(),
                        shown.trim().chars().take(160).collect(),
                    ));
                }
                // The name of what it makes is put together or comes from somewhere else.
                let made = bare.split("object(").nth(1).unwrap_or("").trim_start();
                if !made.starts_with(['"', ',', ')'])
                    || bare.contains("\" &")
                    || bare.contains("\"&")
                {
                    found.push((
                        "hides-something",
                        "It does not say openly what it makes use of.",
                        place.clone(),
                        shown.trim().chars().take(160).collect(),
                    ));
                }
            }
            let letters = bare.matches("chr(").count()
                + bare.matches("chrw(").count()
                + bare.matches("chr$(").count();
            if letters >= 6 || bare.contains("strreverse(") || encoded(code) {
                found.push((
                    "hides-something",
                    "It puts text together in a way that hides what it says.",
                    place.clone(),
                    shown.trim().chars().take(160).collect(),
                ));
            }
        }
    }
    let mut project = vec![];
    let part = |t: &str| parts.iter().any(|p| p.0.to_lowercase().contains(t));
    if let Some(p) = parts
        .iter()
        .find(|p| p.0.to_lowercase().ends_with("vbaproject.bin"))
    {
        if mods.is_empty() {
            project.push("The macros in this file cannot be read, so nothing is known about them.");
        }
        match crate::ole::guard(&p.1) {
            Some((true, _)) => project.push("The macros are locked for viewing in Excel. That is no protection, and all of them were read here."),
            Some((_, true)) => project.push("The macros have a password in Excel. That is no protection, and all of them were read here."),
            _ => {}
        }
        if part("vbaprojectsignature") {
            project.push("The macros carry a signature. Macrorun does not check who made it or whether it still fits.");
        }
    }
    if part("xl/macrosheets/") {
        project.push("There are Excel 4 macro sheets. Macrorun does not look into them, and Excel may run them.");
    }
    if part("xl/externallinks/") {
        project.push("The workbook has links to other files.");
    }
    if part("xl/activex/") || part("xl/embeddings/") {
        project.push(
            "The workbook holds embedded objects or controls that Macrorun does not look into.",
        );
    }
    let strong = |r: &str| {
        matches!(
            r,
            "starts-programs"
                | "downloads"
                | "injects-code"
                | "changes-macros"
                | "stays-on-computer"
                | "changes-registry"
                | "hides-something"
        )
    };
    let kinds = found
        .iter()
        .map(|f| f.0)
        .filter(|r| strong(r))
        .collect::<std::collections::BTreeSet<_>>()
        .len();
    // One of them has good uses. Several together, or one that starts without being asked, deserve a look first.
    let level = if kinds >= 2 || kinds == 1 && !starts.is_empty() {
        "high"
    } else if !found.is_empty() || !project.is_empty() {
        "some"
    } else {
        "none-found"
    };
    Json::Map(vec![
        ("level".into(), str(level)),
        (
            "runs_by_itself".into(),
            Json::List(starts.iter().map(|s| str(s)).collect()),
        ),
        (
            "findings".into(),
            Json::List(
                found
                    .into_iter()
                    .map(|(risk, means, at, code)| {
                        Json::Map(vec![
                            ("risk".into(), str(risk)),
                            ("at".into(), str(&at)),
                            ("code".into(), str(&code)),
                            ("means".into(), str(means)),
                        ])
                    })
                    .collect(),
            ),
        ),
        (
            "workbook".into(),
            Json::List(project.into_iter().map(str).collect()),
        ),
    ])
}
/// A name as the line writes it.
fn original(line: &str, low: &str) -> String {
    line.split([' ', '('])
        .find(|w| w.to_lowercase() == low)
        .unwrap_or(low)
        .into()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn of(kind: Kind, code: &str) -> Json {
        report(
            &[Module {
                name: "M".into(),
                kind,
                code: code.into(),
            }],
            &[],
        )
    }
    fn risks(j: &Json) -> Vec<String> {
        j.get("findings")
            .list()
            .iter()
            .map(|f| {
                format!(
                    "{} {}",
                    f.get("risk").str().unwrap(),
                    f.get("at").str().unwrap()
                )
            })
            .collect()
    }

    #[test]
    fn says_what_macros_could_do() {
        let j = of(
            Kind::Document,
            "Private Sub Workbook_Open()\n  Dim x\n  Set x = CreateObject( _\n    \"WScript.Shell\")\n  x.Run Chr(99) & Chr(97) & Chr(108) & Chr(99) & Chr(46) & Chr(101)\n  Kill \"C:\\a.txt\"\nEnd Sub",
        );
        assert_eq!(j.get("level").str(), Some("high"));
        assert_eq!(
            j.get("runs_by_itself").list()[0].str(),
            Some("M.Workbook_Open")
        );
        assert_eq!(
            risks(&j),
            [
                "starts-programs M:3",
                "hides-something M:5",
                "changes-files M:6"
            ]
        );
        let j = of(
            Kind::Module,
            "Private Declare PtrSafe Function URLDownloadToFile Lib \"urlmon\" Alias \"URLDownloadToFileA\" (ByVal a As Long) As Long\nSub A()\n  y = Shell(\"notepad\", 1)\n  Set o = CreateObject(p & \"x\")\n  Open f For Output As #1\nEnd Sub",
        );
        assert_eq!(
            risks(&j),
            [
                "downloads M:1",
                "calls-windows M:1",
                "starts-programs M:3",
                "uses-other-programs M:4",
                "hides-something M:4",
                "changes-files M:5"
            ]
        );
    }
    #[test]
    fn leaves_ordinary_macros_alone() {
        let j = of(
            Kind::Module,
            "' Shell and Kill in a remark\nSub Report()\n  Dim shell As String, kill As Long\n  kill = 3: shell = \"Shell is a word, Kill it\"\n  Set d = CreateObject(\"Scripting.Dictionary\")\n  Workbooks.Open \"a.xlsx\"\n  Range(\"A1\").Value = kill + 1 ' WScript.Shell\n  MsgBox \"Open the file for output\"\nEnd Sub",
        );
        assert_eq!(j.get("level").str(), Some("none-found"), "{j}");
    }
}
