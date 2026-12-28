//! Dry runs, files that are stored together, and results that Excel gave for the same macros.
use macrorun::book::{Area, World};
use macrorun::json::Json;
use macrorun::{Limits, Outcome, Workbook, WorkbookInput};
use std::path::{Path, PathBuf};
use std::process::Command;

const PARITY: &str = include_str!("excel/ParityScenarios.bas");

fn open<'a>(name: &'a str, bytes: &'a [u8]) -> Workbook {
    Workbook::open(WorkbookInput { name, bytes }).unwrap()
}
fn dry(book: Workbook, name: &str, limits: Limits) -> Outcome {
    book.rehearse(name, &[], limits, false, Some(1000)).unwrap_or_else(|e| panic!("{name}: {e}"))
}
fn base() -> Vec<u8> {
    open("ParityScenarios.bas", PARITY.as_bytes()).run("Setup", &[], Limits::default(), true).unwrap().bytes
}
/// A folder that goes away with the test.
struct Folder(PathBuf);
impl Folder {
    fn new(name: &str) -> Folder {
        let p = std::env::temp_dir().join(format!("macrorun-{name}-{}", std::process::id()));
        std::fs::create_dir(&p).unwrap();
        Folder(p)
    }
    fn names(&self) -> Vec<String> {
        let mut l: Vec<String> = std::fs::read_dir(&self.0).unwrap().map(|e| e.unwrap().file_name().into_string().unwrap()).collect();
        l.sort();
        l
    }
    fn limits(&self) -> Limits {
        Limits { files: Some(self.0.clone()), ..Limits::default() }
    }
}
impl Drop for Folder {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

/// Excel wrote down what it makes of each macro: `python tools/compare_excel_macros.py --save`.
#[test]
fn macros_give_what_excel_gives() {
    let base = base();
    let Json::Map(cases) = Json::parse(include_str!("excel/parity.json")).unwrap() else { panic!() };
    assert_eq!(cases.len(), PARITY.matches("\nPublic Sub ").count() - 1);
    for (name, want) in cases {
        let bytes = open("base.xlsm", &base).run(&name, &[], Limits::default(), false).unwrap_or_else(|e| panic!("{name}: {e}")).bytes;
        let mut w = World::default();
        let b = w.open(&bytes, "result.xlsx").unwrap();
        let sheets: Vec<&str> = w.books[b].sheets.iter().map(|s| &*w.sheets[*s].name).collect();
        assert_eq!(sheets, want.get("sheets").list().iter().map(|s| s.list()[0].str().unwrap()).collect::<Vec<_>>(), "{name}");
        let Json::Map(cells) = want.get("cells") else { panic!() };
        let mut found = 0;
        for (place, x) in cells {
            let (sheet, at) = place.rsplit_once('!').unwrap();
            let a = Area::parse(at).unwrap();
            let c = w.sheets[w.find_sheet(b, sheet).unwrap()].cell(a.r0, a.c0);
            let same = match &x.list()[1] {
                Json::Num(n) => c.v.num().is_ok_and(|v| (v - n).abs() <= 1e-12 * n.abs().max(1.0)),
                Json::Bool(b) => matches!(c.v, macrorun::value::Val::Bool(x) if x == *b),
                Json::Str(s) if s.starts_with('#') && c.v.text().is_ok_and(|t| t.starts_with("Error")) => true,
                Json::Str(s) => c.v.text().is_ok_and(|t| *t == **s),
                _ => matches!(c.v, macrorun::value::Val::Empty),
            };
            assert!(same, "{name}, {place}: {:?}, but Excel has {}", c.v, x.list()[1]);
            assert_eq!(c.f.is_some(), x.list()[0] != Json::Null, "{name}, {place}");
            found += 1;
        }
        let filled = |s: &usize| w.sheets[*s].rows.iter().flatten().filter(|c| c.f.is_some() || !matches!(c.v, macrorun::value::Val::Empty)).count();
        assert_eq!(found, w.books[b].sheets.iter().map(filled).sum::<usize>(), "{name}: number of filled cells");
    }
}

#[test]
fn a_dry_run_names_every_change() {
    let code = r#"
Sub Go()
    Dim s: Set s = Worksheets("Data")
    s.Rows(3).Insert
    s.Rows(6).Delete
    s.Range("D2").Value = 100
    s.Range("A1:B1").Font.Bold = True
    s.Range("H1:I2").Merge
    s.Columns("C").ColumnWidth = 30
    s.Name = "New"
    ThisWorkbook.Names.Add "Tax", "=New!$B$2"
    Worksheets("Out").Visible = False
    Worksheets.Add.Name = "Extra"
End Sub
Sub Nothing_()
    Dim x: x = Worksheets("Data").Range("D2").Value
    Worksheets("Data").Range("D2").Value = x
End Sub
"#;
    let mut w = World::default();
    let b = w.open(&base(), "base.xlsm").unwrap();
    let module = macrorun::source_module(WorkbookInput { name: "Go.bas", bytes: code.as_bytes() }).unwrap();
    w.set_modules(b, vec![module]);
    let file = w.save(b, true);
    let c = dry(open("t.xlsm", &file), "Go", Limits::default()).changes.unwrap();
    let text = |j: &Json| j.to_string();
    assert_eq!(text(c.get("sheets_added")), r#"["Extra"]"#);
    assert_eq!(text(c.get("sheets_renamed")), r#"[{"was":"Data","now":"New"}]"#);
    assert_eq!(text(c.get("names")), r#"[{"name":"Tax","was":null,"now":"=New!$B$2"}]"#);
    let sheet = |n: &str| c.get("sheets").list().iter().find(|s| s.get("sheet").str() == Some(n)).unwrap().clone();
    assert_eq!(text(sheet("Out").get("visibility")), r#""hidden""#);
    // The total is on row 15 still, and only its result is another one.
    assert_eq!(text(sheet("Out").get("recalculated")), r#"["A1"]"#);
    let s = sheet("New");
    assert_eq!(text(s.get("changed")), r#"["D2"]"#, "rows that only moved are no changes");
    assert_eq!(text(s.get("recalculated")), r#"["F2","D15"]"#);
    assert_eq!(text(s.get("merged")), r#"["H1:I2"]"#);
    let moved = s.get("moved").list();
    assert_eq!((text(moved[0].get("action")), text(moved[0].get("range"))), (r#""insert""#.into(), r#""3:3""#.into()));
    // Row 5 of the file, by then row 6.
    let lost = moved[1].get("lost").list();
    assert_eq!((lost.len(), text(lost[1].get("was"))), (6, r#""Date""#.into()));
    assert_eq!(text(lost[5].get("formula_was")), r#""=D6*2""#);
    let formats: Vec<String> = s.get("formats").list().iter().map(text).collect();
    assert!(formats.contains(&r#"{"ranges":["A1:B1"],"bold":[false,true]}"#.into()), "{formats:?}");
    assert!(formats.iter().any(|f| f.starts_with(r#"{"ranges":["C:C"],"width":"#)), "{formats:?}");
    let c = dry(open("t.xlsm", &file), "Nothing_", Limits::default()).changes.unwrap();
    assert_eq!(c.get("any"), &Json::Bool(false), "{c}");
}

#[test]
fn the_list_can_be_cut_short_but_the_ranges_are_complete() {
    let code = "Sub Go()\nRange(\"A1:C500\").Value = 1\nRange(\"E5\").Formula = \"=1+1\"\nEnd Sub";
    let c = open("t.bas", code.as_bytes()).rehearse("Go", &[], Limits::default(), false, Some(3)).unwrap().changes.unwrap();
    let s = &c.get("sheets").list()[0];
    assert_eq!(s.get("changed").to_string(), r#"["A1:C500","E5"]"#);
    assert_eq!((s.get("cells").list().len(), s.get("not_listed").num(), c.get("cells").num()), (3, Some(1498.0), Some(1501.0)));
}

const FILES: &str = r#"
Sub Go()
    MkDir "new"
    Open "new\a.txt" For Output As #1
    Print #1, "one"
    Close #1
    Open "new\a.txt" For Append As #1
    Print #1, "two"
    Close #1
    FileCopy "new\a.txt", "copy.txt"
    Open "old.txt" For Output As #1
    Print #1, "changed"
    Close #1
    Kill "gone.txt"
    Name "copy.txt" As "named.txt"
    Debug.Print Dir("*.txt") & "," & Dir & "," & Dir & "|" & FileLen("new\a.txt")
End Sub
Sub Fails()
    Go
    Range("A1").Value = 1 / 0
End Sub
"#;

#[test]
fn files_are_stored_together_or_not_at_all() {
    let f = Folder::new("files");
    let before = ["gone.txt", "old.txt"];
    before.iter().for_each(|n| std::fs::write(f.0.join(n), "as it was").unwrap());
    let same = || {
        assert_eq!(f.names(), before);
        assert_eq!(std::fs::read_to_string(f.0.join("old.txt")).unwrap(), "as it was");
    };
    // A macro that fails at its end has done nothing.
    assert!(open("t.bas", FILES.as_bytes()).run("Fails", &[], f.limits(), false).is_err());
    same();
    let mut o = dry(open("t.bas", FILES.as_bytes()), "Go", f.limits());
    assert_eq!(o.log, ["named.txt,old.txt,|10"]);
    let mut list: Vec<String> = o.changes.as_ref().unwrap().get("files").list().iter().map(|x| format!("{} {}", x.get("action").str().unwrap(), x.get("path").str().unwrap())).collect();
    list.sort();
    assert_eq!(list, ["create named.txt", "create new/a.txt", "create_folder new", "delete gone.txt", "replace old.txt"]);
    same();
    // The workbook cannot get its name, so the files of the macro stay as they were too.
    assert!(o.commit(Some(&f.0.join("old.txt"))).unwrap_err().contains("already exists"));
    same();
    assert!(o.commit(Some(&f.0.join("nowhere").join("x.xlsx"))).unwrap_err().contains("No file was changed"));
    same();
    let out = f.0.join("result.xlsx");
    o.commit(Some(&out)).unwrap();
    assert_eq!(f.names(), ["named.txt", "new", "old.txt", "result.xlsx"]);
    assert_eq!(std::fs::read_to_string(f.0.join("new").join("a.txt")).unwrap(), "one\r\ntwo\r\n");
    assert_eq!(std::fs::read_to_string(f.0.join("old.txt")).unwrap(), "changed\r\n");
    assert_eq!(std::fs::read(out).unwrap(), o.bytes);
}

#[test]
fn a_dry_run_of_the_program_writes_nothing() {
    let f = Folder::new("dry");
    std::fs::write(f.0.join("t.bas"), FILES.replace("Kill \"gone.txt\"\n", "")).unwrap();
    std::fs::write(f.0.join("old.txt"), "as it was").unwrap();
    let run = |l: &[&str]| Command::new(env!("CARGO_BIN_EXE_macrorun")).current_dir(&f.0).args(l).output().unwrap();
    let o = run(&["t.bas", "Go", "--files", ".", "--dry-run"]);
    let text = String::from_utf8(o.stdout).unwrap();
    assert!(o.status.success() && text.contains("File: replace old.txt") && text.contains("changes nothing in the workbook"), "{text}");
    assert_eq!(f.names(), ["old.txt", "t.bas"]);
    assert!(!run(&["t.bas", "Go", "--dry-run", "-o", "x.xlsx"]).status.success());
}

/// Nothing that a macro can call leads out of this process.
#[test]
fn macros_cannot_reach_the_network_or_other_programs() {
    for line in [
        "Shell \"cmd /c echo\"",
        "Set x = CreateObject(\"WScript.Shell\")",
        "Set x = CreateObject(\"MSXML2.XMLHTTP\")",
        "Set x = CreateObject(\"WinHttp.WinHttpRequest.5.1\")",
        "Set x = CreateObject(\"Shell.Application\")",
        "Set x = CreateObject(\"Outlook.Application\")",
        "Set x = CreateObject(\"ADODB.Connection\")",
        "Set x = CreateObject(\"ADODB.Stream\")",
        "Set x = GetObject(\"winmgmts:\")",
        "Workbooks.Open \"http://127.0.0.1/a.xlsx\"",
        "Workbooks.Open \"\\\\127.0.0.1\\share\\a.xlsx\"",
        "ThisWorkbook.FollowHyperlink \"http://127.0.0.1/\"",
        "Application.Run \"'C:\\other.xlsm'!Other\"",
        "ThisWorkbook.SaveAs \"\\\\127.0.0.1\\share\\a.xlsx\"",
        "SendKeys \"a\"",
        "x = Environ(\"PATH\"): If x = \"\" Then Err.Raise 5",
        "Range(\"A1\").Formula = \"=WEBSERVICE(\"\"http://127.0.0.1/\"\")\": Calculate: If IsError(Range(\"A1\").Value) Or IsEmpty(Range(\"A1\").Value) Then Err.Raise 5",
    ] {
        let code = format!("Sub Go()\nDim x\n{line}\nEnd Sub");
        let f = Folder::new("alone");
        assert!(open("t.bas", code.as_bytes()).run("Go", &[], f.limits(), false).is_err(), "{line}");
        assert!(f.names().is_empty(), "{line}");
    }
    // Excel's web queries are left out, and the macro's user is told so.
    let query = open("t.bas", b"Sub Go()\nActiveSheet.QueryTables.Add \"URL;http://127.0.0.1/\", Range(\"A1\")\nEnd Sub").run("Go", &[], Limits::default(), false).unwrap();
    assert!(query.notes.iter().any(|n| n.contains("querytables: seen as empty")), "{:?}", query.notes);
    let bad = open("t.bas", b"Declare PtrSafe Function Beep_ Lib \"kernel32\" Alias \"Beep\" (ByVal a As Long, ByVal b As Long) As Long\nSub Go()\nBeep_ 1, 1\nEnd Sub").run("Go", &[], Limits::default(), false);
    assert!(bad.is_err());
    // Only the server uses the network, and only the time zone asks another program, with fixed words.
    let src = Path::new(env!("CARGO_MANIFEST_DIR")).join("src");
    for e in std::fs::read_dir(src).unwrap() {
        let p = e.unwrap().path();
        let t = std::fs::read_to_string(&p).unwrap();
        let name = p.file_name().unwrap().to_str().unwrap();
        assert!(!t.contains("std::net") || name == "http.rs", "{name}");
        assert_eq!(t.matches("process::Command").count(), usize::from(name == "format.rs"), "{name}");
        assert_eq!(t.matches("Command::new").count(), usize::from(name == "format.rs"), "{name}");
    }
}
