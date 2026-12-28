//! Compares formulas with what Excel gave for them, which tools/record_formulas.py keeps in tests/excel/formulas.tsv.
use macrorun::book::{Area, Formula, World};
use macrorun::calc;
use macrorun::json::Json;
use macrorun::run::Vm;
use macrorun::value::Val;

/// Answers that differ on purpose or for a reason that is not the formula's: each with why.
const KNOWN: &[(&str, &str)] = &[(
    "XIRR(I1:I6,E1:E6)",
    "Excel stops searching after eight digits",
)];

fn same(want: &Json, have: &Val) -> bool {
    match (want, have) {
        (Json::Null, Val::Empty) => true,
        (Json::Null, Val::Double(n)) => *n == 0.0,
        (Json::Bool(a), Val::Bool(b)) => a == b,
        (Json::Str(a), Val::Str(b)) => **a == **b,
        // Excel's own distributions are right to about this much.
        (Json::Num(a), Val::Double(b)) => {
            (a - b).abs() <= 1e-9 * a.abs().max(b.abs()) || (a - b).abs() < 1e-13
        }
        (Json::Map(_), Val::Err(e)) => want.get("e").str() == Some(calc::err_text(*e)),
        _ => false,
    }
}

#[test]
fn formulas_give_what_excel_gives() {
    let mut world = World::default();
    let book = world.blank("formulas.xlsx");
    let sheet = world.books[book].sheets[0];
    let program = macrorun::parse::compile(&[]).unwrap();
    let mut vm = Vm::new(world, book, program);
    let (mut good, mut bad) = (0, vec![]);
    for line in include_str!("excel/formulas.tsv").lines() {
        let (what, answer) = line.split_once('\t').unwrap();
        let answer = Json::parse(answer).unwrap();
        if let Some(name) = what.strip_prefix('@') {
            let a = Area::parse(name).unwrap();
            let x = vm.w.sheets[sheet].at(a.r0, a.c0);
            match &answer {
                Json::Str(s) if s.starts_with('=') => x.f = Some(Formula::new(&s[1..])),
                Json::Str(s) => x.v = Val::from(&s[..]),
                Json::Bool(b) => x.v = Val::Bool(*b),
                Json::Num(n) => x.v = Val::Double(*n),
                _ => unreachable!(),
            }
            vm.w.version += 1;
            continue;
        }
        let (r, c) = (0, 19);
        vm.w.sheets[sheet].at(r, c).f = Some(Formula::flowing(what, r, c));
        vm.w.sheets[sheet].spills = true;
        vm.w.version += 1;
        calc::settle(&mut vm);
        let f = vm.w.sheets[sheet].cell(r, c).f.clone().unwrap();
        let area = f.array.get().unwrap();
        let rows = answer.list();
        let size = (rows.len() as u32, rows[0].list().len() as u32);
        let known = vm.notes.is_empty();
        let ok = known
            && (area.rows(), area.cols()) == size
            && rows.iter().enumerate().all(|(i, row)| {
                row.list().iter().enumerate().all(|(j, want)| {
                    same(want, &vm.w.sheets[sheet].cell(r + i as u32, c + j as u32).v)
                })
            });
        if ok {
            good += 1;
        } else if !KNOWN.iter().any(|k| k.0 == what) {
            let have: Vec<Vec<&Val>> = (area.r0..=area.r1)
                .map(|r| {
                    (area.c0..=area.c1)
                        .map(|c| &vm.w.sheets[sheet].cell(r, c).v)
                        .collect()
                })
                .collect();
            bad.push(format!(
                "={what}\n    Excel    {answer}\n    Macrorun {}",
                if known {
                    format!("{have:?}")
                } else {
                    "not worked out".into()
                }
            ));
        }
        vm.notes.clear();
        // Everything that it filled goes again.
        vm.w.sheets[sheet].at(r, c).f = None;
        vm.w.sheets[sheet].at(r, c).v = Val::Empty;
        vm.w.version += 1;
        calc::settle(&mut vm);
    }
    assert!(
        bad.is_empty(),
        "{good} right, {} not:\n{}",
        bad.len(),
        bad.join("\n")
    );
    assert!(good > 2000);
}
