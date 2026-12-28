use macrorun::book::World;
use macrorun::json::Json;
use macrorun::{Limits, Workbook, WorkbookInput, source_module};
use std::io::Write;
use std::path::PathBuf;
use std::process::{Command, Stdio};

const REPORT: &str = r#"
Option Explicit
Sub MakeReport()
    Dim row As Long
    For row = 1 To 3
        Cells(row, 1).Value = row * 2
    Next
    Range("B1").Formula = "=SUM(A1:A3)"
    Range("B2").Formula = "=COUNTIF(A1:A3,"">2"")"
    Range("B3").Formula = "=MEDIAN(A1:A3)"
    Range("B4").Formula = "=FIND(""c"",""abcd"")"
    Range("B5").Formula = "=XMATCH(4,A1:A3)"
    Range("C1").Formula = "=IFNA(_xlfn.XMATCH(8,A1:A3),""XMATCH("")"
    Debug.Print Range("B1").Value
End Sub
"#;

fn source(code: &str) -> Workbook {
    Workbook::open(WorkbookInput {
        name: "Report.bas",
        bytes: code.as_bytes(),
    })
    .unwrap()
}

fn number_at(world: &World, row: u32, column: u32) -> f64 {
    let value = &world.sheets[0].cell(row, column).v;
    assert!(
        value.is_num(),
        "expected a number in ({row}, {column}), got {value:?}"
    );
    value.num().unwrap()
}

#[test]
fn runs_macros_and_saves_recalculated_formulas() {
    let result = source(REPORT)
        .run("Report.MakeReport", &[], Limits::default(), false)
        .unwrap();
    assert_eq!(result.log, [" 12"]);
    assert!(result.notes.is_empty(), "{:?}", result.notes);
    let mut world = World::default();
    let book = world.open(&result.bytes, "report.xlsx").unwrap();
    assert!(world.books[book].mods.is_empty());
    assert_eq!(
        (0..5)
            .map(|row| number_at(&world, row, 1))
            .collect::<Vec<_>>(),
        [12., 2., 4., 3., 2.]
    );
    assert_eq!(
        world.sheets[0].cell(0, 1).f.as_ref().unwrap().text.as_ref(),
        "SUM(A1:A3)"
    );
    assert_eq!(
        world.sheets[0].cell(4, 1).f.as_ref().unwrap().text.as_ref(),
        "XMATCH(4,A1:A3)"
    );
    assert_eq!(
        world.sheets[0].cell(0, 2).f.as_ref().unwrap().text.as_ref(),
        "IFNA(XMATCH(8,A1:A3),\"XMATCH(\")"
    );
}

#[test]
fn modes_keep_the_first_tied_value_and_report_no_duplicates() {
    let result = source(r#"
Sub Modes()
    Range("A1").Formula = "=MODE(4,2,4,2)"
    Range("A2").Formula = "=_xlfn.MODE.SNGL(2,4,4,2)"
    Range("A3").Formula = "=IFNA(MODE(1,2,3),42)"
End Sub
"#)
    .run("Modes", &[], Limits::default(), false)
    .unwrap();
    let mut world = World::default();
    world.open(&result.bytes, "modes.xlsx").unwrap();
    assert_eq!(number_at(&world, 0, 0), 4.0);
    assert_eq!(number_at(&world, 1, 0), 2.0);
    assert_eq!(number_at(&world, 2, 0), 42.0);
}

#[test]
fn packs_lists_and_runs_embedded_modules() {
    let module = source_module(WorkbookInput {
        name: "Report.bas",
        bytes: REPORT.as_bytes(),
    })
    .unwrap();
    let packed = Workbook::pack(vec![module]).unwrap();
    let input = || WorkbookInput {
        name: "report.xlsm",
        bytes: &packed,
    };
    let report = Workbook::open(input()).unwrap().inspect().unwrap();
    assert_eq!(
        report.get("macros").list(),
        &[Json::Str("Report.MakeReport".into())]
    );
    assert!(report.get("diagnostics").list().is_empty());
    let result = Workbook::open(input())
        .unwrap()
        .run("MakeReport", &[], Limits::default(), true)
        .unwrap();
    let mut world = World::default();
    let book = world.open(&result.bytes, "result.xlsm").unwrap();
    assert_eq!(world.books[book].mods.len(), 1);
    assert!(world.books[book].mods[0].code.contains("Sub MakeReport()"));
    assert_eq!(number_at(&world, 0, 1), 12.0);
}

#[test]
fn excel_authored_formulas_inherit_number_format_from_the_source_range() {
    for (name, bytes, expected) in [
        (
            "ledger.xlsm",
            include_bytes!("excel/ledger.xlsm").as_slice(),
            3.6875,
        ),
        (
            "ledger-1904.xlsm",
            include_bytes!("excel/ledger-1904.xlsm").as_slice(),
            3.5625,
        ),
    ] {
        let result = Workbook::open(WorkbookInput { name, bytes })
            .unwrap()
            .run(
                "LedgerScenarios.BuildSummary",
                &[],
                Limits::default(),
                false,
            )
            .unwrap();
        let mut world = World::default();
        let book = world.open(&result.bytes, "result.xlsx").unwrap();
        let report = &world.sheets[world.find_sheet(book, "Report").unwrap()];
        let average = report.cell(3, 1);
        assert_eq!(average.v.num().unwrap(), expected);
        assert_eq!(
            world.books[book].styles.code(average.style).as_ref(),
            "0.00"
        );
        let conditional_total = report.cell(2, 1);
        assert_eq!(
            world.books[book]
                .styles
                .code(conditional_total.style)
                .as_ref(),
            "General"
        );
    }
}

#[test]
fn excel_authored_workbooks_store_dates_in_their_own_date_system() {
    for (name, bytes, expected, date1904) in [
        (
            "ledger.xlsm",
            include_bytes!("excel/ledger.xlsm").as_slice(),
            45842.,
            false,
        ),
        (
            "ledger-1904.xlsm",
            include_bytes!("excel/ledger-1904.xlsm").as_slice(),
            44380.,
            true,
        ),
    ] {
        let result = Workbook::open(WorkbookInput { name, bytes })
            .unwrap()
            .run(
                "LedgerScenarios.TransformRanges",
                &[],
                Limits::default(),
                true,
            )
            .unwrap();
        let mut world = World::default();
        let book = world.open(&result.bytes, "result.xlsm").unwrap();
        assert_eq!(world.books[book].date1904, date1904);
        let report = &world.sheets[world.find_sheet(book, "Report").unwrap()];
        let date = report.cell(0, 6);
        assert_eq!(date.v.num().unwrap(), expected);
        assert_eq!(
            world.books[book].styles.code(date.style).as_ref(),
            "yyyy-mm-dd"
        );
    }
}

#[test]
fn handles_byref_arrays_and_named_arguments() {
    let program = r#"
Sub Increase(ByRef n As Long, Optional ByVal amount As Long = 2)
    n = n + amount
End Sub
Function Main(ByVal start As Long) As Long
    Dim values(1 To 2) As Long
    values(1) = start
    Increase values(1), amount:=5
    Increase values(2)
    Main = values(1) + values(2)
End Function
"#;
    let result = source(program)
        .run("Main", &["10".into()], Limits::default(), false)
        .unwrap();
    assert_eq!(result.value, "17");
}

#[test]
fn passes_inputbox_answers_and_buffers_output() {
    let program = r#"
Sub Prompt()
    Debug.Print "Hello " & InputBox("Name?")
End Sub
"#;
    let limits = Limits {
        answers: vec!["Ada".into()],
        ..Limits::default()
    };
    let result = source(program).run("Prompt", &[], limits, false).unwrap();
    assert_eq!(result.log, ["Hello Ada"]);
}

#[test]
fn exposes_handled_and_unhandled_vba_errors() {
    let program = r#"
Sub Handled()
    On Error Resume Next
    Err.Raise 5
    Debug.Print Err.Number
End Sub
Sub Unhandled()
    Err.Raise 5
End Sub
"#;
    let result = source(program)
        .run("Handled", &[], Limits::default(), false)
        .unwrap();
    assert_eq!(result.log, [" 5"]);
    let error = source(program)
        .run("Unhandled", &[], Limits::default(), false)
        .err()
        .unwrap();
    assert!(error.contains("VBA error 5"), "{error}");
}

#[test]
fn caps_loops_even_when_vba_handles_errors() {
    let program = r#"
Sub Main()
    On Error Resume Next
    Do
    Loop
End Sub
"#;
    let limits = Limits {
        steps: 64,
        ..Limits::default()
    };
    let error = source(program)
        .run("Main", &[], limits, false)
        .err()
        .unwrap();
    assert!(error.contains("takes too long"), "{error}");
}

#[test]
fn does_not_run_host_processes_or_use_files_by_default() {
    let program = r#"
Sub Host()
    Shell "ignored"
End Sub
Sub FileAccess()
    Open "example.txt" For Output As #1
    Print #1, "example"
    Close #1
End Sub
"#;
    let process = source(program)
        .run("Host", &[], Limits::default(), false)
        .err()
        .unwrap();
    assert!(process.contains("may not start programs"), "{process}");
    let file = source(program)
        .run("FileAccess", &[], Limits::default(), false)
        .err()
        .unwrap();
    assert!(file.contains("files are off limits"), "{file}");
}

#[test]
fn rejects_missing_macros_invalid_workbooks_and_duplicate_modules() {
    let bad = Workbook::open(WorkbookInput {
        name: "bad.xlsm",
        bytes: b"invalid",
    });
    assert!(bad.is_err());
    let error = source(REPORT)
        .run("Unknown", &[], Limits::default(), false)
        .err()
        .unwrap();
    assert!(error.contains("no macro called Unknown"), "{error}");
    let module = || {
        source_module(WorkbookInput {
            name: "Report.bas",
            bytes: REPORT.as_bytes(),
        })
        .unwrap()
    };
    assert!(
        Workbook::pack(vec![module(), module()])
            .unwrap_err()
            .contains("Duplicate")
    );
}

#[test]
fn accepts_utf8_and_windows_1252_module_sources() {
    let module = source_module(WorkbookInput {
        name: "export.bas",
        bytes:
            b"Attribute VB_Name = \"Report\"\r\nSub Main()\r\nDebug.Print \"caf\xe9\"\r\nEnd Sub",
    })
    .unwrap();
    assert_eq!(module.name, "Report");
    assert!(module.code.contains("café"));
    let result = source("\u{feff}Sub Main()\nDebug.Print \"café\"\nEnd Sub")
        .run("Main", &[], Limits::default(), false)
        .unwrap();
    assert_eq!(result.log, ["café"]);
}

struct Workspace(PathBuf);

impl Workspace {
    fn new() -> Self {
        let nonce = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let path =
            std::env::temp_dir().join(format!("macrorun-test-{}-{nonce}", std::process::id()));
        std::fs::create_dir(&path).unwrap();
        Self(path)
    }

    fn command(&self) -> Command {
        let mut command = Command::new(env!("CARGO_BIN_EXE_macrorun"));
        command.current_dir(&self.0);
        command
    }
}

impl Drop for Workspace {
    fn drop(&mut self) {
        std::fs::remove_dir_all(&self.0).expect("remove the generated test directory");
    }
}

#[test]
fn cli_packs_runs_and_refuses_to_replace_existing_files() {
    let workspace = Workspace::new();
    std::fs::write(workspace.0.join("Report.bas"), REPORT).unwrap();
    let packed = workspace
        .command()
        .args(["pack", "Report.bas", "-o", "report.xlsm"])
        .output()
        .unwrap();
    assert!(
        packed.status.success(),
        "{}",
        String::from_utf8_lossy(&packed.stderr)
    );
    let listed = workspace
        .command()
        .args(["list", "report.xlsm"])
        .output()
        .unwrap();
    assert!(listed.status.success());
    assert_eq!(
        String::from_utf8_lossy(&listed.stdout).trim(),
        "Report.MakeReport"
    );
    let args = ["report.xlsm", "MakeReport", "--json", "-o", "result.xlsx"];
    let finished = workspace.command().args(args).output().unwrap();
    assert!(
        finished.status.success(),
        "{}",
        String::from_utf8_lossy(&finished.stderr)
    );
    assert_eq!(
        Json::parse(&String::from_utf8_lossy(&finished.stdout))
            .unwrap()
            .get("log")
            .list(),
        &[Json::Str(" 12".into())]
    );
    let path = workspace.0.join("result.xlsx");
    let original = std::fs::read(&path).unwrap();
    let rejected = workspace.command().args(args).output().unwrap();
    assert!(!rejected.status.success());
    assert_eq!(std::fs::read(path).unwrap(), original);
}

#[test]
fn mcp_lists_inspects_and_runs_macros_without_exposing_host_files() {
    let workspace = Workspace::new();
    std::fs::write(workspace.0.join("Report.bas"), REPORT).unwrap();
    let mut child = workspace
        .command()
        .arg("mcp")
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .spawn()
        .unwrap();
    let mut input = child.stdin.take().unwrap();
    input.write_all(br#"{"jsonrpc":"2.0","id":1,"method":"tools/list"}
{"jsonrpc":"2.0","id":2,"method":"tools/call","params":{"name":"inspect","arguments":{"path":"Report.bas"}}}
{"jsonrpc":"2.0","id":3,"method":"tools/call","params":{"name":"run","arguments":{"path":"Report.bas","macro":"MakeReport","output":"result.xlsx"}}}
{"jsonrpc":"2.0","id":4,"method":"tools/call","params":{"name":"inspect","arguments":{"path":".."}}}
"#).unwrap();
    drop(input);
    let response = child.wait_with_output().unwrap();
    assert!(response.status.success());
    let raw = String::from_utf8(response.stdout).unwrap();
    let responses = raw
        .lines()
        .map(|line| Json::parse(line).unwrap())
        .collect::<Vec<_>>();
    assert_eq!(responses.len(), 4, "{raw}");
    assert_eq!(responses[0].get("result").get("tools").list().len(), 3);
    for response in &responses[1..3] {
        assert_eq!(
            response.get("result").get("isError"),
            &Json::Bool(false),
            "{response}"
        );
    }
    assert_eq!(responses[3].get("result").get("isError"), &Json::Bool(true));
    assert!(workspace.0.join("result.xlsx").is_file());
}

#[test]
fn opt_in_file_operations_require_the_allowed_folder() {
    let workspace = Workspace::new();
    let program = r#"
Sub WriteFile()
    Open "written.txt" For Output As #1
    Print #1, "ok"
    Close #1
End Sub
Sub Outside()
    Open "../macrorun-outside.txt" For Input As #1
End Sub
"#;
    let limits = || Limits {
        files: Some(workspace.0.clone()),
        ..Limits::default()
    };
    source(program)
        .run("WriteFile", &[], limits(), false)
        .unwrap();
    assert!(
        std::fs::read_to_string(workspace.0.join("written.txt"))
            .unwrap()
            .starts_with("ok")
    );
    let rejected = source(program)
        .run("Outside", &[], limits(), false)
        .err()
        .unwrap();
    assert!(rejected.contains("outside the folder"), "{rejected}");
}

#[test]
fn damaged_workbooks_are_rejected_or_opened_without_a_panic() {
    let module = source_module(WorkbookInput {
        name: "Report.bas",
        bytes: REPORT.as_bytes(),
    })
    .unwrap();
    let packed = Workbook::pack(vec![module]).unwrap();
    let count = std::env::var("FUZZ")
        .ok()
        .and_then(|n| n.parse().ok())
        .unwrap_or(300);
    let mut seed = 17_u64;
    let mut random = || {
        seed = seed.wrapping_mul(6364136223846793005).wrapping_add(1);
        (seed >> 32) as usize
    };
    for case in 0..count {
        let mut bytes = packed.clone();
        if case % 8 == 0 {
            bytes.truncate(random() % bytes.len());
        } else {
            for _ in 0..1 + case % 6 {
                let index = random() % bytes.len();
                bytes[index] ^= 1 << (random() % 8);
            }
        }
        if let Ok(workbook) = Workbook::open(WorkbookInput {
            name: "damaged.xlsm",
            bytes: &bytes,
        }) {
            let _diagnostics = workbook.inspect();
        }
    }
}

#[test]
fn xml_preserves_quoted_delimiters_and_stops_at_a_truncated_unicode_tag() {
    use macrorun::xml::{Ev, attr, read};
    let mut events = read("<row note=\"x > y\"/><壊");
    let Some(Ev::Open("row", attrs, true)) = events.next() else {
        panic!("expected a self-closing row")
    };
    assert_eq!(attr(attrs, "note"), Some("x > y"));
    assert!(events.next().is_none());
}

#[test]
fn results_that_fill_several_cells_do_as_in_excel() {
    let input = WorkbookInput {
        name: "Spill.bas",
        bytes: include_bytes!("excel/Spill.bas"),
    };
    let result = Workbook::open(input)
        .unwrap()
        .run("Go", &[], Limits::default(), false)
        .unwrap();
    let mut world = World::default();
    let book = world.open(&result.bytes, "spill.xlsx").unwrap();
    let log = world.sheets[world.find_sheet(book, "Log").unwrap()]
        .rows
        .iter()
        .skip(1)
        .map(|r| r[0].v.text().unwrap().to_string())
        .collect::<Vec<_>>();
    let want: Vec<&str> = include_str!("excel/spill.txt").lines().collect();
    assert_eq!(log, want);
    // Opened again, the first cells still have their formulas and the others only show a part.
    let sheet = &world.sheets[0];
    assert!(sheet.spills);
    assert!(
        macrorun::calc::own(sheet.cell(0, 9), 0, 9)
            .is_some_and(|f| f.spill && &*f.text == "SEQUENCE(2,3)")
    );
    assert!(macrorun::calc::own(sheet.cell(1, 9), 1, 9).is_none());
}

#[test]
fn check_says_what_macros_could_do() {
    let input = WorkbookInput {
        name: "a.bas",
        bytes: b"Sub Auto_Open()\n  Shell \"calc\"\nEnd Sub",
    };
    let report = Workbook::open(input).unwrap().inspect().unwrap();
    let safety = report.get("safety");
    assert_eq!(safety.get("level").str(), Some("high"));
    assert_eq!(
        safety.get("findings").list()[0].get("at").str(),
        Some("a:2")
    );
    let clean = Workbook::open(WorkbookInput {
        name: "Report.bas",
        bytes: REPORT.as_bytes(),
    })
    .unwrap()
    .inspect()
    .unwrap();
    assert_eq!(clean.get("safety").get("level").str(), Some("none-found"));
}
