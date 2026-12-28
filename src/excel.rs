//! Excel's objects as macros see them: Application, Workbooks, Worksheets, Range and what belongs to them.

use crate::book::{Area, COLS, Cell, Formula, ROWS, Sheet, World, col_name, map_refs, moved, quoted};
use crate::calc::{self, At, Fx, Rule, X};
use crate::format::{is_calendar_date, is_date, read_date, show};
use crate::names::{F, N};
use crate::parse::{Name, Sort as Kind};
use crate::run::{Args, Coll, Obj, Rng, Vm};
use crate::style::{Styles, palette, palette_index, swap};
use crate::value::{Res, Type, Val, fail, fault, parse, say};
use crate::vba;
use crate::xml::{Node, escape, unescape};
use std::cell::RefCell;
use std::collections::{BTreeMap, HashMap, HashSet, VecDeque};
use std::rc::Rc;

/// What Excel keeps besides the workbooks.
pub struct Ui {
    pub events: bool,
    /// What Dir still has to give.
    pub listing: VecDeque<String>,
    /// Settings that only have to be remembered.
    props: HashMap<String, Val>,
    clip: Option<(Rc<Rng>, bool)>,
    /// The active cell, where it is not the first of the selection.
    at: Option<(usize, u32, u32)>,
    find: Find,
    filters: HashMap<usize, Filter>,
    sorts: HashMap<usize, Sorting>,
    /// Sheets that are protected from people but not from macros.
    open: HashSet<usize>,
    pub paths: HashMap<usize, String>,
    pub saved: HashSet<usize>,
}
impl Default for Ui {
    fn default() -> Ui {
        Ui { events: true, listing: Default::default(), props: Default::default(), clip: None, at: None, find: Default::default(), filters: Default::default(), sorts: Default::default(), open: Default::default(), paths: Default::default(), saved: Default::default() }
    }
}
#[derive(Clone)]
struct Find {
    what: String,
    formulas: bool,
    whole: bool,
    cols: bool,
    back: bool,
    case: bool,
}
impl Default for Find {
    fn default() -> Find {
        Find { what: String::new(), formulas: true, whole: false, cols: false, back: false, case: false }
    }
}
#[derive(Clone, Default)]
struct Filter {
    area: Option<Area>,
    fields: BTreeMap<u32, (Vec<Val>, i32)>,
}
#[derive(Clone, Default)]
struct Sorting {
    fields: Vec<(Area, bool)>,
    area: Option<Area>,
    header: i32,
    case: bool,
    right: bool,
}

const ALL: Area = Area { r0: 0, c0: 0, r1: ROWS - 1, c1: COLS - 1 };
const DOWN: i32 = -4121;
const UP: i32 = -4162;
const LEFT: i32 = -4159;
const RIGHT: i32 = -4161;
const NONE: i32 = -4142;

fn obj(o: Obj) -> Res<Val> {
    Ok(Val::Obj(o))
}
fn cells(sheet: usize, areas: Vec<Area>) -> Res<Val> {
    by(sheet, areas, 'c')
}
fn by(sheet: usize, areas: Vec<Area>, by: char) -> Res<Val> {
    obj(Obj::Range(Rc::new(Rng { sheet, areas, by })))
}
fn bad<T>(what: &str) -> Res<T> {
    say(1004, what)
}
fn no<T>(o: &Obj, n: &Name) -> Res<T> {
    say(438, format!("{}.{} is not supported", o.name(), n.s))
}
/// Moves a block; error 1004 if it leaves the sheet.
fn offset(a: &Area, dr: i64, dc: i64) -> Res<Area> {
    let go = |v: u32, d: i64, max: u32| u32::try_from(v as i64 + d).ok().filter(|v| *v < max);
    match (go(a.r0, dr, ROWS), go(a.r1, dr, ROWS), go(a.c0, dc, COLS), go(a.c1, dc, COLS)) {
        (Some(r0), Some(r1), Some(c0), Some(c1)) => Ok(Area { r0, c0, r1, c1 }),
        _ => bad("Application-defined or object-defined error: this lies outside the sheet"),
    }
}
fn column(v: &Val) -> Res<u32> {
    if let Val::Str(s) = v && !s.is_empty() && s.chars().all(|c| c.is_ascii_alphabetic()) {
        return Area::parse(&format!("{s}1")).map(|a| a.c0).ok_or_else(|| fault(1004));
    }
    match v.long()? { n if n >= 1 && n <= COLS as i32 => Ok(n as u32 - 1), _ => fail(1004) }
}

/// The n-th range of a For Each.
pub fn nth(r: &Rc<Rng>, mut k: usize, mut i: u64) -> Option<(Val, usize, u64)> {
    loop {
        let a = r.areas.get(k)?;
        let n = match r.by { 'r' => a.rows() as u64, 'k' => a.cols() as u64, _ => a.size() };
        if i < n {
            let w = a.cols() as u64;
            let x = match r.by {
                'r' => Area { r0: a.r0 + i as u32, r1: a.r0 + i as u32, ..*a },
                'k' => Area { c0: a.c0 + i as u32, c1: a.c0 + i as u32, ..*a },
                _ => Area::one(a.r0 + (i / w) as u32, a.c0 + (i % w) as u32),
            };
            return Some((by(r.sheet, vec![x], r.by).ok()?, k, i + 1));
        }
        (k, i) = (k + 1, 0);
    }
}
/// What For Each goes through.
pub fn items(vm: &mut Vm, o: &Obj) -> Res<Vec<Val>> {
    let val = |o| Val::Obj(o);
    Ok(match o {
        Obj::Books => (0..vm.w.books.len()).filter(|b| !vm.w.books[*b].closed).map(|b| val(Obj::Book(b))).collect(),
        Obj::Sheets(b) => vm.w.books[*b].sheets.iter().map(|s| val(Obj::Sheet(*s))).collect(),
        Obj::Areas(r) => r.areas.iter().map(|a| cells(r.sheet, vec![*a])).collect::<Res<_>>()?,
        Obj::Names(b) => vm.w.books[*b].names.iter().map(|n| val(Obj::Name(*b, n.name.as_str().into()))).collect(),
        Obj::Tables(s) => (0..vm.w.sheets[*s].tables.len()).map(|t| val(Obj::Table(*s, t, 't', None))).collect(),
        Obj::Table(s, t, k @ ('r' | 'c'), None) => (0..table_count(vm, *s, *t, *k)?).map(|i| val(Obj::Table(*s, *t, *k, Some(i)))).collect(),
        Obj::Dict(d) => d.borrow().items.iter().flatten().map(|x| x.0.clone()).collect(),
        Obj::Borders(r) => (7..=12).map(|i| val(Obj::Border(r.clone(), i))).collect(),
        Obj::Quiet(_) => vec![],
        Obj::Inst(_) => {
            // A class may hand on its collection.
            for n in ["newenum", "items", "item"] {
                if let Ok(Val::Obj(Obj::Coll(c))) = get(vm, o, &Name::new(n), Args::default()) {
                    return Ok(c.borrow().items.iter().map(|x| x.1.clone()).collect());
                }
            }
            return fail(438);
        }
        _ => return fail(438),
    })
}
/// The property that stands for the object.
pub fn default(vm: &mut Vm, o: &Obj) -> Res<Val> {
    match o {
        Obj::Range(r) => value(vm, r, false),
        Obj::App => Ok("Microsoft Excel".into()),
        Obj::Err => Ok(Val::Long(vm.err.0)),
        Obj::Name(..) => get(vm, o, &Name::new("refersto"), Args::default()),
        Obj::Table(_, _, 't', _) | Obj::Table(_, _, 'c', Some(_)) => get(vm, o, &Name::new("name"), Args::default()),
        Obj::Coll(c) if c.borrow().kind == "Match" => Ok(c.borrow().items[0].1.clone()),
        Obj::Nothing => fail(91),
        Obj::Inst(_) => fail(438),
        _ => fail(438),
    }
}

/// Reads text such as A1:B2, Sheet2!C3, a name or Table1[Price].
pub fn find_range(vm: &mut Vm, book: usize, sheet: usize, s: &str) -> Res<Rng> {
    if let Some(a) = Area::parse(s.trim()) {
        return Ok(Rng { sheet, areas: vec![a], by: 'c' });
    }
    let (mut parts, mut deep, mut quote) = (vec![String::new()], 0, false);
    for c in s.chars() {
        quote ^= c == '\'';
        deep += match c { '[' | '(' if !quote => 1, ']' | ')' if !quote => -1, _ => 0 };
        if c == ',' && deep == 0 && !quote { parts.push(String::new()) } else { parts.last_mut().unwrap().push(c) }
    }
    let mut o = Rng { sheet, areas: vec![], by: 'c' };
    for p in parts {
        let mut at = At {
            book,
            sheet,
            r: 0,
            c: 0,
            arr: false,
            deep: 0,
            lets: vec![],
            calls: 0,
        };
        let got = calc::parse(p.trim(), &vm.w, book, sheet).map(|f| calc::eval(vm, &mut at, &f));
        match got {
            Some(Ok(X::R(s, a))) => { o.sheet = s; o.areas.push(a) }
            Some(Ok(X::U(l))) if !l.is_empty() => { o.sheet = l[0].0; o.areas.extend(l.iter().map(|x| x.1)) }
            _ => return bad(&format!("Method 'Range' of object '_Worksheet' failed: there is no {}", p.trim())),
        }
    }
    Ok(o)
}
fn as_range(vm: &mut Vm, v: &Val, sheet: usize) -> Res<Rc<Rng>> {
    match v {
        Val::Obj(Obj::Range(r)) => Ok(r.clone()),
        Val::Obj(Obj::Table(s, t, k, i)) => Ok(Rc::new(table_range(vm, *s, *t, *k, *i)?)),
        Val::Str(s) => Ok(Rc::new(find_range(vm, vm.w.sheets[sheet].book, sheet, s)?)),
        Val::Obj(_) => fail(13),
        _ => fail(1004),
    }
}
fn range_of(vm: &mut Vm, sheet: usize, a: &Args) -> Res<Val> {
    let one = as_range(vm, a.need(0, "cell1")?, sheet)?;
    let Some(two) = a.get(1, "cell2").cloned() else { return obj(Obj::Range(Rc::new(Rng { by: 'c', ..(*one).clone() }))) };
    let two = as_range(vm, &two, sheet)?;
    if one.sheet != two.sheet || !matches!(a.v.first(), Some(Val::Str(_))) && one.sheet != sheet {
        return bad("Method 'Range' of object '_Worksheet' failed: the cells belong to another sheet");
    }
    let (x, y) = (one.areas[0], two.areas[0]);
    cells(one.sheet, vec![Area { r0: x.r0.min(y.r0), c0: x.c0.min(y.c0), r1: x.r1.max(y.r1), c1: x.c1.max(y.c1) }])
}
/// Cells(2, 3), Rows(2), Columns("B:C") and the like within a block.
fn part(vm: &mut Vm, r: &Rng, how: char, a: &Args) -> Res<Val> {
    let b = r.areas[0];
    if a.is_empty() {
        return by(r.sheet, r.areas.clone(), how);
    }
    let i = vm.plain(a.need(0, "rowindex")?.clone())?;
    match how {
        'r' | 'k' => {
            if let Val::Str(s) = &i && s.contains(':') {
                let x = Area::parse(s).filter(|x| if how == 'r' { x.full_rows() } else { x.full_cols() }).ok_or_else(|| fault(1004))?;
                let x = if how == 'r' { Area { c0: 0, c1: b.cols() - 1, ..x } } else { Area { r0: 0, r1: b.rows() - 1, ..x } };
                return by(r.sheet, vec![offset(&x, b.r0 as i64, b.c0 as i64)?], how);
            }
            let x = if how == 'r' {
                let n = i.long()? as i64;
                offset(&Area { r1: b.r0, ..b }, n - 1, 0)?
            } else {
                let n = if matches!(i, Val::Str(_)) { column(&i)? as i64 } else { i.long()? as i64 - 1 };
                offset(&Area { c1: b.c0, ..b }, 0, n)?
            };
            by(r.sheet, vec![x], how)
        }
        _ => {
            let Some(c) = a.get(1, "columnindex").cloned() else {
                if matches!(i, Val::Str(_)) && parse(&i.text()?).is_none() {
                    return fail(13);
                }
                let n = i.num()? as i64 - 1;
                let w = b.cols() as i64;
                return cells(r.sheet, vec![offset(&Area::one(b.r0, b.c0), n.div_euclid(w), n.rem_euclid(w))?]);
            };
            let c = vm.plain(c)?;
            let c = if matches!(&c, Val::Str(s) if parse(s).is_none()) { column(&c)? as i64 } else { c.long()? as i64 - 1 };
            cells(r.sheet, vec![offset(&Area::one(b.r0, b.c0), i.long()? as i64 - 1, c)?])
        }
    }
}

/// Days between the VBA/Excel 1900 serials and a workbook's 1904 serials.
const DATE_1904_OFFSET: f64 = 1462.0;

fn worksheet_date(n: f64, date1904: bool) -> f64 {
    if date1904 && n >= 1.0 { n - DATE_1904_OFFSET } else { n }
}

/// The value of a cell for a macro: dates and money by the format of the cell.
fn one(vm: &mut Vm, s: usize, r: u32, c: u32, plain: bool) -> Val {
    let v = calc::cell(vm, s, r, c);
    if let Val::Double(n) = v && !plain {
        let sheet = &vm.w.sheets[s];
        let book = &vm.w.books[sheet.book];
        let style = sheet.style(r, c);
        return match book.styles.kind(style) {
            1 if is_calendar_date(book.styles.code(style)) => {
                let date = if book.date1904 && n >= 1.0 { n + DATE_1904_OFFSET } else { n };
                if (0.0..2958466.0).contains(&date) { Val::Date(date) } else { v }
            }
            2 if n.abs() < 9e14 => Val::Money((n * 1e4).round() as i64),
            _ => v,
        };
    }
    v
}
pub fn value(vm: &mut Vm, r: &Rng, plain: bool) -> Res<Val> {
    let a = r.areas[0];
    if a.size() == 1 {
        return Ok(one(vm, r.sheet, a.r0, a.c0, plain));
    }
    if a.size() > 40_000_000 {
        return say(7, "Out of memory: this reads a whole sheet");
    }
    let mut o = Vec::with_capacity(a.size() as usize);
    calc::refresh(vm, r.sheet, &a);
    for c in a.c0..=a.c1 {
        for row in a.r0..=a.r1 {
            o.push(one(vm, r.sheet, row, c, plain));
        }
    }
    Ok(Val::grid(a.rows() as usize, a.cols() as usize, o))
}
fn text(vm: &mut Vm, s: usize, r: u32, c: u32) -> String {
    let v = calc::cell(vm, s, r, c);
    let sheet = &vm.w.sheets[s];
    let book = &vm.w.books[sheet.book];
    let code = book.styles.code(sheet.style(r, c));
    match v {
        Val::Err(e) => calc::err_text(e).into(),
        Val::Double(n) if book.date1904 && n >= 0.0 && is_calendar_date(code) => {
            show(&Val::Double(n + DATE_1904_OFFSET), code, false)
        }
        v => show(&v, code, false),
    }
}
fn formula(vm: &Vm, s: usize, r: u32, c: u32) -> Val {
    let x = vm.w.sheets[s].cell(r, c);
    let part = x.f.is_some();
    match calc::own(x, r, c) {
        Some(f) => format!("={}", f.text).into(),
        None if part => "".into(),
        None => match &x.v {
            Val::Err(e) => calc::err_text(*e).into(),
            Val::Double(n) => crate::book::general(*n).into(),
            Val::Bool(b) => if *b { "TRUE" } else { "FALSE" }.into(),
            Val::Empty => "".into(),
            v => v.clone(),
        },
    }
}

/// R[1]C[-2] as seen from a cell, made into A1 references.
pub fn from_r1c1(s: &str, r: u32, c: u32) -> Res<String> {
    let b = s.as_bytes();
    let word = |x: u8| x.is_ascii_alphanumeric() || x == b'_' || x == b'.' || x >= 128;
    // One axis: R, R5 or R[-2]; gives place, fixed or not, and how long it is.
    let axis = |i: usize, k: u8, me: u32| -> Option<(i64, bool, usize)> {
        if b.get(i)?.to_ascii_uppercase() != k {
            return None;
        }
        if b.get(i + 1) == Some(&b'[') {
            let n = s[i + 2..].find(']')?;
            return Some((me as i64 + s[i + 2..i + 2 + n].trim().parse::<i64>().ok()?, false, n + 3));
        }
        let n = b[i + 1..].iter().take_while(|x| x.is_ascii_digit()).count();
        if n == 0 { Some((me as i64, false, 1)) } else { Some((s[i + 1..i + 1 + n].parse::<i64>().ok()? - 1, true, n + 1)) }
    };
    type Axis = Option<(i64, bool)>;
    let cell = |i: usize| -> Option<(Axis, Axis, usize)> {
        let (row, n) = axis(i, b'R', r).map_or((None, 0), |x| (Some((x.0, x.1)), x.2));
        let (col, m) = axis(i + n, b'C', c).map_or((None, 0), |x| (Some((x.0, x.1)), x.2));
        let end = i + n + m;
        (n + m > 0 && !b.get(end).is_some_and(|x| word(*x) || *x == b'(' || *x == b'!')).then_some((row, col, n + m))
    };
    let (mut o, mut i) = (String::new(), 0);
    while i < b.len() {
        let from = i;
        match b[i] {
            q @ (b'"' | b'\'') => {
                i += 1;
                while i < b.len() && b[i] != q {
                    i += 1;
                }
                i = (i + 1).min(b.len());
            }
            x if word(x) => {
                if let Some((row, col, n)) = cell(i) {
                    let mut end = (row, col);
                    i += n;
                    let mut two = row.is_none() || col.is_none();
                    if b.get(i) == Some(&b':') && let Some((r2, c2, m)) = cell(i + 1) && r2.is_some() == row.is_some() && c2.is_some() == col.is_some() {
                        end = (r2, c2);
                        i += 1 + m;
                        two = true;
                    }
                    let show = |r: Option<(i64, bool)>, c: Option<(i64, bool)>| -> Res<String> {
                        let mut t = String::new();
                        if let Some((c, fixed)) = c {
                            t += &format!("{}{}", if fixed { "$" } else { "" }, col_name(c.rem_euclid(COLS as i64) as u32));
                        }
                        if let Some((r, fixed)) = r {
                            t += &format!("{}{}", if fixed { "$" } else { "" }, r.rem_euclid(ROWS as i64) + 1);
                        }
                        Ok(t)
                    };
                    o += &show(row, col)?;
                    if two {
                        o += ":";
                        o += &show(end.0, end.1)?;
                    }
                    continue;
                }
                while i < b.len() && word(b[i]) {
                    i += 1;
                }
            }
            _ => i += 1,
        }
        o += &s[from..i];
    }
    Ok(o)
}
fn to_r1c1(s: &str, r: u32, c: u32) -> String {
    map_refs(s, |x| {
        let ax = |k: char, v: u32, fixed: bool, me: u32| if fixed { format!("{k}{}", v + 1) } else if v == me { k.to_string() } else { format!("{k}[{}]", v as i64 - me as i64) };
        let a = x.area;
        let (rows, cols) = (!a.full_cols(), !a.full_rows());
        let end = |r1: u32, c1: u32, i: usize| format!("{}{}", if rows { ax('R', r1, x.abs[i], r) } else { String::new() }, if cols { ax('C', c1, x.abs[i + 1], c) } else { String::new() });
        let (p, q) = (end(a.r0, a.c0, 0), end(a.r1, a.c1, 2));
        Some(if x.two && p != q { format!("{}{p}:{q}", x.pre) } else { format!("{}{p}", x.pre) })
    })
}

/// How a value goes in: as Value and Formula do it, as FormulaR1C1, as it is.
#[derive(Clone, Copy, PartialEq)]
enum How {
    Value,
    Plain,
    R1c1,
    /// As Formula2 does it: the result fills the cells beside it.
    Flow,
    FlowR1c1,
}
impl How {
    fn r1c1(self) -> bool {
        matches!(self, How::R1c1 | How::FlowR1c1)
    }
}
/// What typed text turns into, and the format that it brings along.
fn typed(s: &str) -> (Val, Option<&'static str>) {
    let t = s.trim();
    if t.is_empty() || t.len() > 40 {
        return (s.into(), None);
    }
    if t.eq_ignore_ascii_case("true") || t.eq_ignore_ascii_case("false") {
        return (t.eq_ignore_ascii_case("true").into(), None);
    }
    if t.starts_with('#') && let Some(e) = [calc::NULL, calc::DIV0, calc::VALUE, calc::REF, calc::NAME, calc::NUM, calc::NA].into_iter().find(|e| calc::err_text(*e).eq_ignore_ascii_case(t)) {
        return (Val::Err(e), None);
    }
    let first = t.as_bytes()[0];
    if first.is_ascii_digit() || matches!(first, b'-' | b'+' | b'.' | b'(' | b'$' | b'%') {
        if let Some(p) = t.strip_suffix('%') {
            if let Some(n) = parse(p.trim()) {
                return (Val::Double(n / 100.0), Some(if p.contains('.') { "0.00%" } else { "0%" }));
            }
        } else if let Some(n) = parse(t).filter(|_| !t.contains('&') && !t.to_lowercase().contains('d')) {
            let money = t.contains('$');
            let code = if money { Some(if t.contains('.') { "$#,##0.00_);[Red]($#,##0.00)" } else { "$#,##0_);[Red]($#,##0)" }) } else if t.contains(['e', 'E']) { Some("0.00E+00") } else if t.contains(',') { Some(if t.contains('.') { "#,##0.00" } else { "#,##0" }) } else { None };
            return (Val::Double(n), code);
        }
    }
    let digits = t.bytes().any(|c| c.is_ascii_digit());
    if digits && let Some(n) = read_date(t).filter(|n| *n >= 0.0) {
        let words = t.bytes().any(|c| c.is_ascii_alphabetic());
        let time = t.contains(':');
        let half = t.to_lowercase().ends_with('m') && time;
        let seps = t.matches(['/', '-']).count();
        let secs = t.matches(':').count() == 2;
        let code = match (time, words && !half) {
            (true, _) if n < 1.0 => match (half, secs) { (true, true) => "h:mm:ss AM/PM", (true, false) => "h:mm AM/PM", (false, true) => "h:mm:ss", _ => "h:mm" },
            (true, _) => "m/d/yyyy h:mm",
            (false, true) if t.split(['-', ' ', '/']).count() == 2 => if t.starts_with(|c: char| c.is_ascii_digit()) && t.split(['-', ' ', '/']).nth(1).is_some_and(|p| p.starts_with(|c: char| c.is_ascii_alphabetic())) { "d-mmm" } else if n.fract() == 0.0 && t.rsplit(['-', ' ', '/']).next().is_some_and(|p| p.len() == 4) { "mmm-yy" } else { "d-mmm" },
            (false, true) => "d-mmm-yy",
            _ if seps == 1 => if t.rsplit(['/', '-']).next().is_some_and(|p| p.len() == 4) { "mmm-yy" } else { "d-mmm" },
            _ => "m/d/yyyy",
        };
        return (Val::Double(n), Some(code));
    }
    (s.into(), None)
}

fn formula_number_format(world: &World, formula: &Fx) -> Option<Rc<str>> {
    match formula {
        Fx::Ref(sheet, area) => {
            let sheet = &world.sheets[*sheet];
            let code = world.books[sheet.book].styles.code(sheet.style(area.r0, area.c0));
            (!code.eq_ignore_ascii_case("General") && code.as_ref() != "@").then(|| code.clone())
        }
        Fx::Bin('+', parts) => {
            formula_number_format(world, &parts.0).or_else(|| formula_number_format(world, &parts.1))
        }
        Fx::Call(F::average | F::sum | F::min, _, args) => {
            args.iter().find_map(|argument| formula_number_format(world, argument))
        }
        Fx::Call(F::today | F::date, _, _) => Some("m/d/yyyy".into()),
        Fx::Call(F::now, _, _) => Some("m/d/yyyy h:mm".into()),
        Fx::Call(F::time, _, _) => Some("h:mm AM/PM".into()),
        Fx::Call(F::pmt | F::pv | F::fv | F::ipmt | F::ppmt | F::sln | F::npv, _, _) => Some("$#,##0.00_);[Red]($#,##0.00)".into()),
        Fx::Call(F::rate | F::irr, _, _) => Some("0%".into()),
        Fx::Call(F::round, _, args) if matches!(args.first(), Some(Fx::Call(..))) => formula_number_format(world, &args[0]),
        _ => None,
    }
}

/// Has it R[1] or C[-1] outside quotes? Tables are never named R or C.
fn relative_r1c1(t: &str) -> bool {
    let b = t.as_bytes();
    let mut quote = 0;
    (0..b.len()).any(|i| {
        if quote != 0 {
            quote = if b[i] == quote { 0 } else { quote };
        } else if matches!(b[i], b'"' | b'\'') {
            quote = b[i];
        } else if b[i] == b'[' && i > 0 && matches!(b[i - 1], b'R' | b'r' | b'C' | b'c') && b.get(i + 1).is_some_and(|x| x.is_ascii_digit() || *x == b'-') {
            let from = b[..i - 1].iter().rposition(|x| !x.is_ascii_alphanumeric() && *x != b'_').map_or(0, |p| p + 1);
            return b[from..i - 1].iter().enumerate().all(|(k, x)| if k == 0 { matches!(x, b'R' | b'r') } else { x.is_ascii_digit() });
        }
        false
    })
}
fn enter(vm: &mut Vm, s: usize, r: u32, c: u32, v: Val, how: How) -> Res<()> {
    let book = vm.w.sheets[s].book;
    let date1904 = vm.w.books[book].date1904;
    let style = vm.w.sheets[s].style(r, c);
    let code = vm.w.books[book].styles.code(style).clone();
    let mut f = None;
    let (v, new) = match v {
        Val::Str(t) => {
            if t.len() > 32767 && t.chars().count() > 32767 {
                return bad("a cell holds at most 32767 characters");
            }
            if *code == *"@" && !(t.starts_with('=') && how.r1c1()) {
                (
                    if t.is_empty() {
                        Val::Empty
                    } else {
                        Val::Str(t)
                    },
                    None,
                )
            } else if t.starts_with('=') && t.len() > 1 {
                let mut x = if how.r1c1() {
                    from_r1c1(&t[1..], r, c)?
                } else {
                    t[1..].to_string()
                };
                let mut parsed =
                    calc::parse(&x, &vm.w, book, s).filter(|_| how.r1c1() || !relative_r1c1(&x));
                // Excel takes =RC[-1] here too.
                if parsed.is_none() && !how.r1c1() && relative_r1c1(&x) {
                    x = from_r1c1(&x, r, c)?;
                    parsed = calc::parse(&x, &vm.w, book, s);
                }
                let Some(parsed) = parsed else {
                    return bad(&format!("Application-defined or object-defined error: ={x} is not a formula"));
                };
                let x = crate::prefix::shown(&x);
                f = Some(
                    if matches!(how, How::Flow | How::FlowR1c1) && parsed.wide() {
                        vm.w.sheets[s].spills = true;
                        Formula::flowing(&x, r, c)
                    } else {
                        Formula::new(&x)
                    },
                );
                (Val::Empty, formula_number_format(&vm.w, &parsed))
            } else if let Some(q) = t.strip_prefix('\'') {
                (q.into(), None)
            } else if t.is_empty() {
                (Val::Empty, None)
            } else {
                let (v, code) = typed(&t);
                let v = match v {
                    Val::Double(n) if code.is_some_and(is_calendar_date) => Val::Double(worksheet_date(n, date1904)),
                    v => v,
                };
                (v, code.map(Rc::from))
            }
        }
        Val::Date(n) if how == How::Plain => (Val::Double(n), None),
        Val::Date(n) => {
            let code = if n.fract() == 0.0 { "m/d/yyyy" } else if n.abs() < 1.0 { "h:mm:ss AM/PM" } else { "m/d/yyyy h:mm" };
            (Val::Double(worksheet_date(n, date1904)), Some(code.into()))
        }
        // Excel keeps only whole cents of it, except with Value2.
        Val::Money(n) if how != How::Plain => (Val::Double(((n.unsigned_abs() + 50) / 100) as f64 * n.signum() as f64 / 100.0), Some("$#,##0.00_);($#,##0.00)".into())),
        Val::Money(n) => (Val::Double(n as f64 / 1e4), None),
        Val::Err(e) if !(2000..=2050).contains(&e) => (Val::Double(e as f64), None),
        v @ (Val::Double(_) | Val::Bool(_) | Val::Err(_) | Val::Empty) => (v, None),
        Val::Missing | Val::Null => (Val::Empty, None),
        Val::Obj(_) | Val::Arr(_) | Val::Rec(_) => return bad("Application-defined or object-defined error: this cannot go into a cell"),
        v => (Val::Double(v.num()?), None),
    };
    let new = new.filter(|_| code.eq_ignore_ascii_case("General")).map(|k| vm.w.books[book].styles.set_code(style, &k));
    if matches!(v, Val::Empty) && f.is_none() && vm.w.sheets[s].rows.get(r as usize).is_none_or(|x| x.len() <= c as usize) {
        return Ok(());
    }
    let x = vm.w.sheets[s].at(r, c);
    (x.v, x.f) = (v, f);
    if let Some(n) = new {
        x.style = n;
    }
    vm.w.version += 1;
    Ok(())
}
/// Stops changes to protected cells.
fn allowed(vm: &Vm, r: &Rng) -> Res<()> {
    let s = &vm.w.sheets[r.sheet];
    if s.part("sheetProtection").is_none_or(|p| !p.contains("sheet=\"1\"")) || vm.ui.open.contains(&r.sheet) {
        return Ok(());
    }
    let st = &vm.w.books[s.book].styles;
    for a in &r.areas {
        // Cells that were never made are locked.
        let b = s.clip(a);
        if b != Some(*a) || (a.r0..=a.r1).any(|r| (a.c0..=a.c1).any(|c| st.locked(s.style(r, c)))) {
            return bad("The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet.");
        }
    }
    Ok(())
}
fn write(vm: &mut Vm, r: &Rc<Rng>, v: Val, how: How) -> Res<()> {
    allowed(vm, r)?;
    for a in &r.areas {
        // Values in one part of an array formula cannot change alone.
        if let Some(f) = vm.w.sheets[r.sheet]
            .cell(a.r0, a.c0)
            .f
            .as_ref()
            .filter(|f| !f.spill)
            .and_then(|f| f.array.get())
            && (a.meet(&f) != Some(f))
            && f.size() > 1
        {
            return bad("You can't change part of an array.");
        }
        let a = if matches!(v, Val::Empty) { match vm.w.sheets[r.sheet].clip(a) { Some(a) => a, None => continue } } else { *a };
        if a.size() > 40_000_000 {
            return say(7, "Out of memory: this fills a whole sheet");
        }
        match &v {
            Val::Arr(x) => {
                let (rows, cols) = match x.dims[..] {
                    [(p, q)] => (1, (q - p + 1) as u32),
                    [(p, q), (s, t)] => ((q - p + 1) as u32, (t - s + 1) as u32),
                    _ => return bad("Application-defined or object-defined error"),
                };
                let flat = x.dims.len() == 1;
                for i in 0..a.rows() {
                    for j in 0..a.cols() {
                        // One row or column goes on for all of them.
                        let (p, q) = (if rows == 1 { 0 } else { i }, if cols == 1 { 0 } else { j });
                        let v = if p < rows && q < cols { x.items[if flat { q } else { q * rows + p } as usize].clone() } else { Val::Err(calc::NA) };
                        let v = if matches!(v, Val::Obj(_)) { vm.plain(v)? } else { v };
                        enter(vm, r.sheet, a.r0 + i, a.c0 + j, v, how)?;
                    }
                }
            }
            Val::Str(t) if t.starts_with('=') && !how.r1c1() => {
                for i in 0..a.rows() {
                    for j in 0..a.cols() {
                        let t = if i + j == 0 { t.to_string() } else { format!("={}", moved(&t[1..], i as i64, j as i64)) };
                        enter(vm, r.sheet, a.r0 + i, a.c0 + j, t.into(), how)?;
                    }
                }
            }
            v => {
                for i in a.r0..=a.r1 {
                    for j in a.c0..=a.c1 {
                        enter(vm, r.sheet, i, j, v.clone(), how)?;
                    }
                }
            }
        }
    }
    vm.changed(r)
}
/// Gives every cell of a range another look; whole rows and columns keep it for cells to come.
fn restyle(vm: &mut Vm, r: &Rng, mut f: impl FnMut(&mut Styles, u32) -> u32) -> Res<()> {
    allowed(vm, r)?;
    let World { books, sheets, .. } = &mut vm.w;
    let s = &mut sheets[r.sheet];
    let st = &mut books[s.book].styles;
    let mut known: HashMap<u32, u32> = HashMap::new();
    let mut go = |x: u32| *known.entry(x).or_insert_with(|| f(st, x));
    for a in &r.areas {
        s.dirty = true;
        if a.full_cols() || a.full_rows() {
            if a.full_cols() {
                s.split_cols(a.c0, a.c1, |_| {});
                s.cols.iter_mut().filter(|c| c.from >= a.c0 && c.to <= a.c1).for_each(|c| c.style = go(c.style));
                // Rows with a look of their own need cells for it.
                let rows: Vec<u32> = s.info.iter().filter(|i| i.1.style.is_some()).map(|i| *i.0).collect();
                for r in rows {
                    for c in a.c0..=a.c1.min(255) {
                        s.at(r, c);
                    }
                }
            } else {
                for r in a.r0..=a.r1.min(a.r0 + 100_000) {
                    let i = s.info.entry(r).or_default();
                    i.style = Some(go(i.style.unwrap_or(0)));
                }
            }
            for row in s.rows.iter_mut().take(a.r1 as usize + 1).skip(a.r0 as usize) {
                row.iter_mut().take(a.c1 as usize + 1).skip(a.c0 as usize).for_each(|c| c.style = go(c.style));
            }
        } else {
            for r in a.r0..=a.r1 {
                for c in a.c0..=a.c1 {
                    let x = s.at(r, c);
                    x.style = go(x.style);
                }
            }
        }
    }
    Ok(())
}
/// Something about the look of a range: Null if its cells differ.
fn look(vm: &Vm, r: &Rng, f: impl Fn(&Styles, u32) -> Val) -> Val {
    let s = &vm.w.sheets[r.sheet];
    let st = &vm.w.books[s.book].styles;
    let a = r.areas[0];
    let first = s.style(a.r0, a.c0);
    let v = f(st, first);
    let mut seen = vec![first];
    for a in &r.areas {
        // Past the cells that exist only rows and columns count.
        let b = Area { r1: a.r1.min((s.rows.len() as u32).max(a.r0)), c1: a.c1.min(a.c0 + 300), ..*a };
        for r in b.r0..=b.r1 {
            for c in b.c0..=b.c1 {
                let x = s.style(r, c);
                if !seen.contains(&x) {
                    seen.push(x);
                    if !matches!(crate::value::binary(crate::value::Op::Eq, &v, &f(st, x), false), Ok(Val::Bool(true))) {
                        return Val::Null;
                    }
                }
            }
        }
    }
    v
}

fn filled(s: &Sheet, r: u32, c: u32) -> bool {
    let x = s.cell(r, c);
    !matches!(x.v, Val::Empty) || x.f.is_some()
}
fn end(vm: &Vm, r: &Rng, way: i32) -> Res<Area> {
    let s = &vm.w.sheets[r.sheet];
    let (r0, c0) = (r.areas[0].r0 as i64, r.areas[0].c0 as i64);
    let (dr, dc) = match way { DOWN | 4 => (1, 0), UP | 3 => (-1, 0), LEFT | 1 => (0, -1), RIGHT | 2 => (0, 1), _ => return fail(1004) };
    // Rows that a filter hides are passed over.
    let skip = |r: i64| dr != 0 && s.info.get(&(r as u32)).is_some_and(|i| i.hidden);
    let last = if dr != 0 { s.rows.len() as i64 } else { s.rows.get(r0 as usize).map_or(0, |r| r.len() as i64) };
    let max = if dr != 0 { ROWS } else { COLS } as i64 - 1;
    let d = dr + dc;
    let at = |i: i64| if dr != 0 { (i as u32, c0 as u32) } else { (r0 as u32, i as u32) };
    let full = |i: i64| i < last && !skip(i) && { let (r, c) = at(i); filled(s, r, c) };
    let mut i = if dr != 0 { r0 } else { c0 };
    let edge = if d > 0 { max } else { 0 };
    let next = |mut i: i64| { loop { i += d; if i < 0 || i > max || !skip(i) { return i } } };
    let in_sheet = |i: i64| (0..=max).contains(&i);
    let n = next(i);
    let area = |i: i64| { let (r, c) = at(i); Ok(Area::one(r, c)) };
    if !in_sheet(n) {
        return area(i);
    }
    if full(i) && full(n) {
        i = n;
        loop {
            let n = next(i);
            if !in_sheet(n) || !full(n) {
                return area(i);
            }
            i = n;
        }
    }
    i = n;
    if d < 0 && i >= last {
        i = last - 1;
    }
    while in_sheet(i) {
        if full(i) {
            return area(i);
        }
        if d > 0 && i >= last {
            break;
        }
        i = next(i);
    }
    area(edge)
}
fn region(vm: &Vm, r: &Rng) -> Area {
    let s = &vm.w.sheets[r.sheet];
    let mut a = Area::one(r.areas[0].r0, r.areas[0].c0);
    loop {
        let b = Area { r0: a.r0.saturating_sub(1), c0: a.c0.saturating_sub(1), r1: (a.r1 + 1).min(ROWS - 1), c1: (a.c1 + 1).min(COLS - 1) };
        let any = |r0: u32, r1: u32, c0: u32, c1: u32| (r0..=r1).any(|r| (c0..=c1).any(|c| filled(s, r, c)));
        let n = Area {
            r0: if b.r0 < a.r0 && any(b.r0, b.r0, b.c0, b.c1) { b.r0 } else { a.r0 },
            r1: if b.r1 > a.r1 && any(b.r1, b.r1, b.c0, b.c1) { b.r1 } else { a.r1 },
            c0: if b.c0 < a.c0 && any(b.r0, b.r1, b.c0, b.c0) { b.c0 } else { a.c0 },
            c1: if b.c1 > a.c1 && any(b.r0, b.r1, b.c1, b.c1) { b.c1 } else { a.c1 },
        };
        if n == a {
            return a;
        }
        a = n;
    }
}
/// The rows, or columns, that a list of blocks covers.
fn lines(areas: &[Area], rows: bool) -> Vec<u32> {
    let mut l: Vec<u32> = areas.iter().flat_map(|a| if rows { a.r0..=a.r1 } else { a.c0..=a.c1 }).collect();
    l.sort_unstable();
    l.dedup();
    l
}
/// Cells of rows, in runs, joined to blocks.
fn blocks(hit: impl Fn(u32, u32) -> bool, a: &Area) -> Vec<Area> {
    let (mut done, mut open): (Vec<Area>, Vec<Area>) = (vec![], vec![]);
    for r in a.r0..=a.r1 {
        let (mut c, mut next) = (a.c0, vec![]);
        while c <= a.c1 {
            if hit(r, c) {
                let from = c;
                while c <= a.c1 && hit(r, c) {
                    c += 1;
                }
                match open.iter().position(|o| o.c0 == from && o.c1 == c - 1) {
                    Some(i) => next.push(Area { r1: r, ..open.swap_remove(i) }),
                    None => next.push(Area { r0: r, r1: r, c0: from, c1: c - 1 }),
                }
            } else {
                c += 1;
            }
        }
        done.append(&mut open);
        open = next;
    }
    done.append(&mut open);
    done.sort_by_key(|a| (a.r0, a.c0));
    done
}
fn special(vm: &mut Vm, r: &Rng, kind: i32, mask: i32) -> Res<Val> {
    let used = vm.w.sheets[r.sheet].used().unwrap_or(Area::one(0, 0));
    if kind == 11 {
        return cells(r.sheet, vec![Area::one(used.r1, used.c1)]);
    }
    let whole = r.areas.len() == 1 && r.areas[0].size() == 1;
    calc::refresh(vm, r.sheet, &used);
    let s = &vm.w.sheets[r.sheet];
    let kind_of = |v: &Val| match v { Val::Str(_) => 2, Val::Bool(_) => 4, Val::Err(_) => 16, _ => 1 };
    let hidden = |c: u32| s.col(c).is_some_and(|c| c.hidden);
    let mut o = vec![];
    for a in if whole { vec![used] } else { r.areas.clone() } {
        if kind == 12 {
            // Rows past the last that is hidden are all seen.
            let last = s.info.iter().rev().find(|i| i.1.hidden).map_or(0, |i| *i.0 + 1).max(a.r0);
            let c1 = s.cols.iter().filter(|c| c.hidden).map(|c| c.to + 1).max().unwrap_or(0).max(a.c0).min(a.c1);
            let row = |r: u32| s.info.get(&r).is_some_and(|i| i.hidden);
            let (mut rows, mut cols) = (vec![], vec![]);
            let runs = |from: u32, to: u32, end: u32, hid: &dyn Fn(u32) -> bool, out: &mut Vec<(u32, u32)>| {
                for i in from..=to.min(end) {
                    if !hid(i) {
                        match out.last_mut() { Some(l) if l.1 + 1 == i => l.1 = i, _ => out.push((i, i)) }
                    }
                }
                if to < end {
                    match out.last_mut() { Some(l) if l.1 == to => l.1 = end, _ => out.push((to + 1, end)) }
                }
            };
            runs(a.r0, last.min(a.r1), a.r1, &row, &mut rows);
            runs(a.c0, c1, a.c1, &hidden, &mut cols);
            o.extend(rows.iter().flat_map(|r| cols.iter().map(|c| Area { r0: r.0, r1: r.1, c0: c.0, c1: c.1 })));
            continue;
        }
        let Some(a) = a.meet(&used) else { continue };
        o.extend(match kind {
            2 => blocks(|r, c| { let x = s.cell(r, c); x.f.is_none() && !matches!(x.v, Val::Empty) && kind_of(&x.v) & mask != 0 }, &a),
            -4123 => blocks(|r, c| { let x = s.cell(r, c); x.f.is_some() && kind_of(&x.v) & mask != 0 }, &a),
            4 => blocks(|r, c| !filled(s, r, c), &a),
            _ => return say(1004, "SpecialCells of this kind is not supported"),
        });
    }
    if o.is_empty() { bad("No cells were found.") } else { cells(r.sheet, o) }
}

fn meet(a: &[Area], b: &[Area]) -> Vec<Area> {
    a.iter().flat_map(|x| b.iter().filter_map(move |y| x.meet(y))).collect()
}
fn address(a: &Area, row: bool, col: bool) -> String {
    let d = |b: bool| if b { "$" } else { "" };
    crate::book::Ref { pre: "", area: *a, abs: [row, col, row, col], two: a.size() > 1 }.text().replace("$$", d(true))
}

fn hidden_row(s: &Sheet, r: u32) -> bool {
    s.info.get(&r).is_some_and(|i| i.hidden)
}
/// Puts the cells of a range somewhere else. `what`: the xlPaste kinds.
#[allow(clippy::too_many_arguments)]
fn paste(vm: &mut Vm, from: &Rng, to: &Rng, what: i32, op: i32, skip: bool, turn: bool) -> Res<Rc<Rng>> {
    let filter = vm.ui.filters.get(&from.sheet).is_some_and(|f| !f.fields.is_empty());
    let src = &vm.w.sheets[from.sheet];
    let full = from.areas[0];
    let whole = (full.full_cols(), full.full_rows());
    let clip: Vec<Area> = from.areas.iter().filter_map(|a| if whole.0 || whole.1 { src.clip(a) } else { Some(*a) }).collect();
    let mut rows = lines(&clip, true);
    let cols = lines(&clip, false);
    if filter {
        rows.retain(|r| !hidden_row(src, *r));
    }
    if from.areas.len() > 1 && from.areas.iter().any(|a| (a.c0, a.c1) != (full.c0, full.c1) && (a.r0, a.r1) != (full.r0, full.r1)) && clip.iter().map(|a| a.size()).sum::<u64>() != rows.len() as u64 * cols.len() as u64 {
        return bad("This action won't work on multiple selections.");
    }
    for r in &rows {
        for c in &cols {
            calc::cell(vm, from.sheet, *r, *c);
        }
    }
    let src = &vm.w.sheets[from.sheet];
    let grid: Vec<Vec<Cell>> = rows.iter().map(|r| cols.iter().map(|c| Cell { style: src.style(*r, *c), ..src.cell(*r, *c).clone() }).collect()).collect();
    let merges: Vec<Area> = src.merges.iter().filter(|m| clip.iter().any(|a| a.meet(m) == Some(**m))).copied().collect();
    let (h, w) = if turn { (cols.len() as u32, rows.len() as u32) } else { (rows.len() as u32, cols.len() as u32) };
    let mut done = vec![];
    let (other, same) = (vm.w.sheets[from.sheet].book != vm.w.sheets[to.sheet].book, from.sheet == to.sheet);
    let old = if other { Some(std::mem::replace(&mut vm.w.books[vm.w.sheets[from.sheet].book].styles, Styles::new("<styleSheet></styleSheet>", "").unwrap())) } else { None };
    let mut map: HashMap<u32, u32> = HashMap::new();
    for t in &to.areas {
        // It repeats if the place is a multiple of it.
        let fits = |have: u32, n: u32| if n > 0 && have.is_multiple_of(n) && !(whole.0 || whole.1) { have / n } else { 1 };
        let (mut m, mut n) = (fits(t.rows(), h), fits(t.cols(), w));
        if (t.rows() > 1 && m == 1 && t.rows() != h) || (t.cols() > 1 && n == 1 && t.cols() != w) {
            (m, n) = (1, 1);
        }
        for (p, q) in (0..m).flat_map(|p| (0..n).map(move |q| (p, q))) {
            let (r0, c0) = (t.r0 + p * h, t.c0 + q * w);
            if h == 0 || w == 0 {
                continue;
            }
            offset(&Area { r0, c0, r1: r0, c1: c0 }, h as i64 - 1, w as i64 - 1)?;
            for (i, row) in grid.iter().enumerate() {
                for (j, x) in row.iter().enumerate() {
                    let (r, c) = if turn { (r0 + j as u32, c0 + i as u32) } else { (r0 + i as u32, c0 + j as u32) };
                    let empty = matches!(x.v, Val::Empty) && x.f.is_none();
                    if skip && empty {
                        continue;
                    }
                    let values = matches!(what, -4163 | 12 | 13 | 14) && what != 13 || what == -4163;
                    let forms = matches!(what, -4123 | 11);
                    if matches!(what, -4104 | -4122 | 11 | 12 | 13 | 7) {
                        let new = match &old {
                            Some(o) => { let st = &mut vm.w.books[vm.w.sheets[to.sheet].book].styles; *map.entry(x.style).or_insert_with(|| st.import(o, x.style)) }
                            None => x.style,
                        };
                        if new != 0 || vm.w.sheets[to.sheet].style(r, c) != 0 {
                            let code = match what { 11 | 12 => Some(vm.w.books[vm.w.sheets[to.sheet].book].styles.code(new).clone()), _ => None };
                            let st = &mut vm.w.books[vm.w.sheets[to.sheet].book].styles;
                            let y = vm.w.sheets[to.sheet].at(r, c);
                            y.style = match code { Some(k) => st.set_code(y.style, &k), None => new };
                        }
                    }
                    if !(values || forms || matches!(what, -4104 | 13 | 7)) {
                        continue;
                    }
                    let mut v = x.v.clone();
                    let own = calc::own(x, rows[i], cols[j]);
                    if !values
                        && own.is_none()
                        && let Some(a) = x.f.as_ref().and_then(|f| f.array.get())
                        && rows.contains(&a.r0)
                        && cols.contains(&a.c0)
                    {
                        // The formula comes along and fills this cell again.
                        v = Val::Empty;
                    }
                    let mut f = if values {
                        None
                    } else {
                        own.map(|f| {
                            let mut t = moved(
                                &f.text,
                                r as i64 - rows[i] as i64,
                                c as i64 - cols[j] as i64,
                            );
                            if !same && f.text.contains('!') && old.is_some() {
                                t = f.text.to_string();
                            }
                            if f.spill {
                                vm.w.sheets[to.sheet].spills = true;
                                return Formula::flowing(&t, r, c);
                            }
                            Formula::new(&t)
                        })
                    };
                    if matches!(op, 2..=5) {
                        let have = calc::cell(vm, to.sheet, r, c);
                        let (Ok(a), Ok(b)) = (if matches!(have, Val::Str(_)) { fail(13) } else { have.num() }, v.num()) else { continue };
                        v = match op { 2 => a + b, 3 => a - b, 4 => a * b, _ if b == 0.0 => { v = Val::Err(calc::DIV0); f = None; put_cell(vm, to.sheet, r, c, v, f); continue } _ => a / b }.into();
                        f = None;
                    }
                    if empty && op < 2 && vm.w.sheets[to.sheet].rows.get(r as usize).is_none_or(|x| x.len() <= c as usize) {
                        continue;
                    }
                    put_cell(vm, to.sheet, r, c, v, f);
                }
            }
            if matches!(what, -4104 | -4122 | 7 | 13) && !turn {
                let into = Area { r0, c0, r1: r0 + h - 1, c1: c0 + w - 1 };
                let shift = |m: &Area| offset(m, r0 as i64 - rows[0] as i64, c0 as i64 - cols[0] as i64);
                let new: Vec<Area> = merges.iter().filter_map(|m| shift(m).ok()).collect();
                let s = &mut vm.w.sheets[to.sheet];
                s.merges.retain(|m| m.meet(&into).is_none());
                s.merges.extend(new);
            }
            if (whole.0 && what == -4104 || what == 8) && !turn {
                for (j, c) in cols.iter().enumerate() {
                    let (wide, hid) = vm.w.sheets[from.sheet].col(*c).map_or((None, false), |c| (c.width, c.hidden));
                    let k = c0 + j as u32;
                    if vm.w.sheets[to.sheet].col(k).map_or((None, false), |c| (c.width, c.hidden)) != (wide, hid) {
                        vm.w.sheets[to.sheet].split_cols(k, k, |c| (c.width, c.hidden) = (wide, hid));
                    }
                }
            }
            done.push(Area { r0, c0, r1: r0 + h - 1, c1: c0 + w - 1 });
        }
    }
    if let Some(o) = old {
        let b = vm.w.sheets[from.sheet].book;
        vm.w.books[b].styles = o;
    }
    vm.w.version += 1;
    let done = match (done.first(), done.last()) { (Some(a), Some(b)) if to.areas.len() == 1 => vec![Area { r1: b.r1, c1: b.c1, ..*a }], _ => if done.is_empty() { vec![to.areas[0]] } else { done } };
    let r = Rc::new(Rng { sheet: to.sheet, areas: done, by: 'c' });
    if what != -4122 && what != 8 {
        vm.changed(&r)?;
    }
    Ok(r)
}
fn put_cell(vm: &mut Vm, s: usize, r: u32, c: u32, v: Val, f: Option<Rc<Formula>>) {
    let x = vm.w.sheets[s].at(r, c);
    (x.v, x.f) = (v, f);
    vm.w.version += 1;
}
/// Cut and paste: whatever points at the cells follows them.
fn cut(vm: &mut Vm, from: &Rng, to: &Rng) -> Res<()> {
    let (a, t) = (from.areas[0], to.areas[0]);
    let (dr, dc) = (t.r0 as i64 - a.r0 as i64, t.c0 as i64 - a.c0 as i64);
    let into = offset(&a, dr, dc)?;
    let Some(b) = vm.w.sheets[from.sheet].clip(&a) else { return Ok(()) };
    let mut grid = vec![];
    for r in b.r0..=b.r1 {
        for c in b.c0..=b.c1 {
            grid.push((r, c, std::mem::replace(vm.w.sheets[from.sheet].at(r, c), crate::book::BLANK)));
        }
    }
    let merges: Vec<Area> = vm.w.sheets[from.sheet].merges.iter().filter(|m| m.meet(&a) == Some(**m)).copied().collect();
    vm.w.sheets[from.sheet].merges.retain(|m| m.meet(&a) != Some(*m));
    clear(vm, &Rng { sheet: to.sheet, areas: vec![into], by: 'c' }, true, true);
    for (r, c, x) in grid {
        *vm.w.sheets[to.sheet].at((r as i64 + dr) as u32, (c as i64 + dc) as u32) = x;
    }
    vm.w.sheets[to.sheet].merges.extend(merges.iter().filter_map(|m| offset(m, dr, dc).ok()));
    let name = vm.w.sheets[from.sheet].name.to_lowercase();
    let pre = format!("{}!", quoted(&vm.w.sheets[to.sheet].name));
    let book = vm.w.sheets[from.sheet].book;
    let (fs, ts) = (from.sheet, to.sheet);
    vm.w.each_formula(book, |x, on| {
        map_refs(x, |r| {
            let hit = match r.sheet() { Some(n) => n.to_lowercase() == name, None => on == fs || on == ts };
            if hit && a.meet(&r.area) == Some(r.area) {
                r.area = offset(&r.area, dr, dc).ok()?;
                if fs != ts {
                    return Some(crate::book::Ref { pre: &pre, ..*r }.text());
                }
            }
            Some(r.text())
        })
    });
    vm.w.version += 1;
    Ok(())
}
fn clear(vm: &mut Vm, r: &Rng, contents: bool, looks: bool) {
    let s = &mut vm.w.sheets[r.sheet];
    s.dirty = true;
    for a in &r.areas {
        if looks {
            s.merges.retain(|m| m.meet(a).is_none());
            if a.full_cols() && !s.cols.is_empty() {
                s.split_cols(a.c0, a.c1, |c| c.style = 0);
            }
            if a.full_rows() {
                s.info.range_mut(a.r0..=a.r1).for_each(|i| i.1.style = None);
            }
        }
        let Some(b) = s.clip(a) else { continue };
        for row in &mut s.rows[b.r0 as usize..=b.r1 as usize] {
            let end = row.len().min(b.c1 as usize + 1);
            for x in row.iter_mut().take(end).skip(b.c0 as usize) {
                if contents {
                    (x.v, x.f) = (Val::Empty, None);
                }
                if looks {
                    x.style = 0;
                }
            }
        }
    }
    vm.w.version += 1;
}

/// Sorts the rows of a block. Keys are columns; the order is stable.
fn sort(vm: &mut Vm, s: usize, area: Area, keys: &[(u32, bool)], header: i32, case: bool, right: bool) -> Res<()> {
    let Some(mut a) = vm.w.sheets[s].clip(&area) else { return Ok(()) };
    allowed(vm, &Rng { sheet: s, areas: vec![a], by: 'c' })?;
    calc::refresh(vm, s, &a);
    let sheet = &vm.w.sheets[s];
    if sheet.merges.iter().any(|m| m.meet(&a).is_some()) {
        return bad("To do this, all the merged cells need to be the same size.");
    }
    let guess = || {
        // Text over numbers reads as a heading.
        let kind = |r: u32, c: u32| match sheet.cell(r, c).v { Val::Str(_) => 1, Val::Empty => 0, _ => 2 };
        !right && a.rows() > 1 && (a.c0..=a.c1).all(|c| kind(a.r0, c) == 1) && (a.c0..=a.c1).any(|c| kind(a.r0 + 1, c) != 1)
    };
    if header == 1 || header == 0 && guess() {
        if right { a.c0 += 1 } else { a.r0 += 1 }
        if a.r0 > a.r1 || a.c0 > a.c1 {
            return Ok(());
        }
    }
    let list: Vec<u32> = if right { a.c0..=a.c1 } else { a.r0..=a.r1 }.collect();
    let low = |v: &Val| match v { Val::Str(t) => Val::Str(if case { t.clone() } else { t.to_lowercase().into() }), v => v.clone() };
    let rank = |v: &Val| match v { Val::Str(_) => 1, Val::Bool(_) => 2, Val::Err(_) => 3, Val::Empty => 4, _ => 0 };
    let key: Vec<Vec<Val>> = list.iter().map(|i| keys.iter().map(|k| low(&if right { sheet.cell(k.0, *i) } else { sheet.cell(*i, k.0) }.v)).collect()).collect();
    let mut order: Vec<usize> = (0..list.len()).collect();
    order.sort_by(|x, y| {
        for (k, (_, down)) in keys.iter().enumerate() {
            let (p, q) = (&key[*x][k], &key[*y][k]);
            let (m, n) = (rank(p), rank(q));
            // Empty cells stay last either way.
            if m == 4 || n == 4 {
                if m != n {
                    return m.cmp(&n);
                }
                continue;
            }
            let o = if m != n { m.cmp(&n) } else if m == 3 { std::cmp::Ordering::Equal } else if m == 1 { words(p, q) } else { calc::compare(p, q) };
            let o = if *down { o.reverse() } else { o };
            if o.is_ne() {
                return o;
            }
        }
        std::cmp::Ordering::Equal
    });
    let old: Vec<Vec<Cell>> = (a.r0..=a.r1).map(|r| (a.c0..=a.c1).map(|c| Cell { style: sheet.style(r, c), ..sheet.cell(r, c).clone() }).collect()).collect();
    for r in 0..a.rows() {
        for c in 0..a.cols() {
            let (p, q) = if right { (r, order[c as usize] as u32) } else { (order[r as usize] as u32, c) };
            if (p, q) == (r, c) {
                continue;
            }
            let mut x = old[p as usize][q as usize].clone();
            if let Some(f) = &x.f {
                x.f = Some(Formula::new(&moved(&f.text, r as i64 - p as i64, c as i64 - q as i64)));
            }
            *vm.w.sheets[s].at(a.r0 + r, a.c0 + c) = x;
        }
    }
    vm.w.version += 1;
    Ok(())
}
/// Text as Excel sorts it: hyphens and apostrophes count only between equals.
fn words(a: &Val, b: &Val) -> std::cmp::Ordering {
    let (Val::Str(a), Val::Str(b)) = (a, b) else { return calc::compare(a, b) };
    let strip = |s: &str| Val::Str(if s.contains(['-', '\'']) { s.replace(['-', '\''], "").into() } else { s.into() });
    calc::compare(&strip(a), &strip(b)).then_with(|| a.len().cmp(&b.len()))
}

fn filter_of(vm: &mut Vm, s: usize) -> &mut Filter {
    let w = &vm.w;
    vm.ui.filters.entry(s).or_insert_with(|| {
        let mut f = Filter::default();
        if let Some(n) = w.sheets[s].part("autoFilter").and_then(Node::parse) {
            f.area = n.get("ref").and_then(Area::parse);
            for c in n.kids.iter().filter(|k| k.name == "filterColumn") {
                let id = c.get("colId").and_then(|i| i.parse().ok()).unwrap_or(0);
                let Some(k) = c.kids.first() else { continue };
                let op = |n: &str| match n { "greaterThan" => ">", "greaterThanOrEqual" => ">=", "lessThan" => "<", "lessThanOrEqual" => "<=", "notEqual" => "<>", _ => "=" };
                let vals = k.kids.iter().map(|v| { let t = unescape(v.get("val").unwrap_or("")); if k.name == "filters" { t } else { format!("{}{t}", op(v.get("operator").unwrap_or("equal"))) } }.into()).collect();
                f.fields.insert(id, (vals, if k.name == "filters" { 7 } else if k.get("and") == Some("1") { 1 } else { 2 }));
            }
        }
        f
    })
}
/// Hides the rows that do not fit and writes the filter down.
fn apply_filter(vm: &mut Vm, s: usize) -> Res<()> {
    let f = filter_of(vm, s).clone();
    let Some(a) = f.area else {
        vm.w.sheets[s].set_part("autoFilter", String::new());
        return Ok(());
    };
    let last = vm.w.sheets[s].clip(&a).map_or(a.r0, |b| b.r1);
    let mut keep = vec![true; (last - a.r0) as usize];
    let mut xml = format!("<autoFilter ref=\"{}\">", a.name());
    for (k, (l, op)) in &f.fields {
        let c = a.c0 + k;
        let texts: Vec<(Val, String)> = (a.r0 + 1..=last).map(|r| (calc::cell(vm, s, r, c), text(vm, s, r, c))).collect();
        let mut body = String::new();
        match op {
            7 => {
                let want: Vec<String> = l.iter().map(|v| v.text().map(|t| t.strip_prefix('=').unwrap_or(&t).to_lowercase())).collect::<Res<_>>()?;
                texts.iter().zip(&mut keep).for_each(|(t, k)| *k &= want.contains(&t.1.to_lowercase()));
                let blank = if want.iter().any(|w| w.is_empty()) { " blank=\"1\"" } else { "" };
                body += &format!("<filters{blank}>{}</filters>", l.iter().filter_map(|v| v.text().ok()).filter(|t| !matches!(&**t, "" | "=")).map(|t| format!("<filter val=\"{}\"/>", escape(&t))).collect::<String>());
            }
            3..=6 => {
                let mut n: Vec<f64> = texts.iter().filter_map(|t| if let Val::Double(n) = t.0 { Some(n) } else { None }).collect();
                n.sort_by(|a, b| a.total_cmp(b));
                if matches!(op, 3 | 5) {
                    n.reverse();
                }
                let k = l[0].num()?;
                let count = if *op > 4 { (n.len() as f64 * k / 100.0).floor().max(1.0) } else { k } as usize;
                let edge = n.get(count.min(n.len()).saturating_sub(1)).copied().unwrap_or(0.0);
                texts.iter().zip(&mut keep).for_each(|(t, k)| *k &= matches!(t.0, Val::Double(n) if if matches!(op, 3 | 5) { n >= edge } else { n <= edge }));
                body += &format!("<top10{}{} val=\"{k}\" filterVal=\"{edge}\"/>", if matches!(op, 4 | 6) { " top=\"0\"" } else { "" }, if *op > 4 { " percent=\"1\"" } else { "" });
            }
            0..=2 => {
                let fits = |v: &Val, t: &(Val, String)| -> bool {
                    // Without a sign text is compared as it is shown.
                    let s = v.text().unwrap_or_default();
                    let sign = ["<=", ">=", "<>", "=", "<", ">"].iter().find(|o| s.starts_with(**o)).copied().unwrap_or("");
                    let rest = &s[sign.len()..];
                    let same = |t: &(Val, String)| if rest.is_empty() { t.1.is_empty() } else { calc::wild(&t.1, rest) || matches!((&t.0, parse(rest)), (Val::Double(a), Some(b)) if *a == b) };
                    match sign { "" | "=" => same(t), "<>" => !same(t), _ => { let r = match read_date(rest).filter(|_| parse(rest).is_none()) { Some(d) => format!("{sign}{d}"), None => s.to_string() }; Rule::new(&r.into()).fits(&t.0) } }
                };
                texts.iter().zip(&mut keep).for_each(|(t, k)| *k &= if *op == 2 { l.iter().any(|v| fits(v, t)) } else { l.iter().all(|v| fits(v, t)) });
                let custom: String = l.iter().map(|v| {
                    let s = v.text().unwrap_or_default();
                    let (o, n) = [("<=", "lessThanOrEqual"), (">=", "greaterThanOrEqual"), ("<>", "notEqual"), ("=", ""), ("<", "lessThan"), (">", "greaterThan")].iter().find(|o| s.starts_with(o.0)).copied().unwrap_or(("", ""));
                    let rest = &s[o.len()..];
                    format!("<customFilter{} val=\"{}\"/>", if n.is_empty() { String::new() } else { format!(" operator=\"{n}\"") }, if rest.is_empty() { " ".into() } else { escape(rest) })
                }).collect();
                body += &format!("<customFilters{}>{custom}</customFilters>", if *op != 2 && l.len() > 1 { " and=\"1\"" } else { "" });
            }
            _ => return bad("AutoFilter by colour, icon or a moving date is not supported"),
        }
        xml += &format!("<filterColumn colId=\"{k}\">{body}</filterColumn>");
    }
    let sheet = &mut vm.w.sheets[s];
    for (i, k) in keep.iter().enumerate() {
        let r = a.r0 + 1 + i as u32;
        if hidden_row(sheet, r) == *k {
            sheet.info.entry(r).or_default().hidden = !k;
        }
    }
    let in_table = sheet.tables.iter().any(|t| t.area.meet(&a).is_some());
    if in_table {
        sheet.dirty = true;
        vm.note("a filter on a table hides its rows, but its buttons do not show it".into());
    } else {
        sheet.set_part("autoFilter", if f.fields.is_empty() { format!("<autoFilter ref=\"{}\"/>", a.name()) } else { xml + "</autoFilter>" });
    }
    vm.w.version += 1;
    Ok(())
}
fn show_all(vm: &mut Vm, s: usize) -> Res<()> {
    filter_of(vm, s).fields.clear();
    apply_filter(vm, s)
}
fn drop_filter(vm: &mut Vm, s: usize) -> Res<()> {
    show_all(vm, s)?;
    filter_of(vm, s).area = None;
    apply_filter(vm, s)
}

fn matches(vm: &mut Vm, s: usize, r: u32, c: u32, f: &Find) -> bool {
    let x = vm.w.sheets[s].cell(r, c);
    if matches!(x.v, Val::Empty) && x.f.is_none() {
        return f.what.is_empty();
    }
    let t = if f.formulas { formula(vm, s, r, c).text().unwrap_or_default().to_string() } else { text(vm, s, r, c) };
    let (t, w) = if f.case { (t, f.what.clone()) } else { (t.to_lowercase(), f.what.to_lowercase()) };
    if f.what.contains(['*', '?', '~']) {
        let p = if f.whole { w } else { format!("*{w}*") };
        return calc::wild(&t, &p);
    }
    if f.whole { t == w } else { !w.is_empty() && t.contains(&w) }
}
fn search(vm: &mut Vm, r: &Rng, after: Option<(u32, u32)>, back: bool) -> Res<Val> {
    let f = vm.ui.find.clone();
    let Some(used) = vm.w.sheets[r.sheet].used() else { return obj(Obj::Nothing) };
    let mut l: Vec<(u32, u32)> = vec![];
    for a in &r.areas {
        // Empty cells count only when they are looked for.
        let Some(b) = (if f.what.is_empty() && a.size() < 1_000_000 { Some(*a) } else { a.meet(&used) }) else { continue };
        if f.cols { l.extend((b.c0..=b.c1).flat_map(|c| (b.r0..=b.r1).map(move |r| (r, c)))) } else { l.extend((b.r0..=b.r1).flat_map(|r| (b.c0..=b.c1).map(move |c| (r, c)))) }
    }
    if l.is_empty() {
        return obj(Obj::Nothing);
    }
    let at = after.unwrap_or((r.areas[0].r0, r.areas[0].c0));
    let key = |p: &(u32, u32)| if f.cols { (p.1, p.0) } else { *p };
    // Starts behind that cell, and ends with it.
    let k = if r.areas.len() > 1 { l.iter().position(|p| *p == at).map_or(0, |i| i + !back as usize) } else { l.partition_point(|p| if back { key(p) < key(&at) } else { key(p) <= key(&at) }) };
    let n = l.len();
    for i in 0..n {
        let (r1, c1) = if back { l[(k + n - 1 - i) % n] } else { l[(k + i) % n] };
        if matches(vm, r.sheet, r1, c1, &f) {
            return cells(r.sheet, vec![Area::one(r1, c1)]);
        }
    }
    obj(Obj::Nothing)
}
fn find_args(vm: &mut Vm, a: &Args, from: usize) -> Res<()> {
    let w = a.need(0, "what")?.clone();
    let mut f = vm.ui.find.clone();
    f.what = match vm.plain(w)? { v @ Val::Date(_) => show(&v, "m/d/yyyy", false), v => v.text()?.to_string() };
    if let Some(v) = a.get(from, "lookat") { f.whole = v.long()? == 1 }
    if let Some(v) = a.get(from + 1, "searchorder") { f.cols = v.long()? == 2 }
    vm.ui.find = f;
    Ok(())
}

fn table_range(vm: &Vm, s: usize, t: usize, kind: char, i: Option<u32>) -> Res<Rng> {
    let x = vm.w.sheets[s].tables.get(t).ok_or_else(|| fault(9))?;
    let a = x.area;
    let body = Area { r0: a.r0 + x.head as u32, r1: a.r1 - x.total as u32, ..a };
    let area = match (kind, i) { ('r', Some(i)) => Area { r0: body.r0 + i, r1: body.r0 + i, ..a }, ('c', Some(i)) => Area { c0: a.c0 + i, c1: a.c0 + i, ..a }, _ => a };
    Ok(Rng { sheet: s, areas: vec![area], by: 'c' })
}
fn table_body(vm: &Vm, s: usize, t: usize) -> Option<Area> {
    let x = &vm.w.sheets[s].tables[t];
    let b = Area { r0: x.area.r0 + x.head as u32, r1: x.area.r1 - x.total as u32, ..x.area };
    // A table without rows still has an empty one.
    let s = &vm.w.sheets[s];
    (b.r0 <= b.r1 && (b.r0 < b.r1 || (b.c0..=b.c1).any(|c| filled(s, b.r0, c)) || !x.dirty)).then_some(b)
}
fn table_count(vm: &Vm, s: usize, t: usize, k: char) -> Res<u32> {
    Ok(if k == 'c' { vm.w.sheets[s].tables[t].area.cols() } else { table_body(vm, s, t).map_or(0, |b| b.rows()) })
}

fn sheet_named(vm: &mut Vm, b: usize, v: &Val) -> Res<Obj> {
    let v = vm.plain(v.clone())?;
    let hit = match &v {
        Val::Str(s) => vm.w.find_sheet(b, s),
        Val::Arr(a) => match a.items.first() { Some(v) => { let v = v.clone(); return sheet_named(vm, b, &v) } None => None },
        v => usize::try_from(v.long()? as i64 - 1).ok().and_then(|i| vm.w.books[b].sheets.get(i).copied()),
    };
    hit.map(Obj::Sheet).ok_or_else(|| fault(9))
}
fn book_named(vm: &Vm, v: &Val) -> Res<Obj> {
    let open = |b: &usize| !vm.w.books[*b].closed;
    let mut l = (0..vm.w.books.len()).filter(open);
    let hit = match v { Val::Str(s) => l.find(|b| vm.w.books[*b].name.eq_ignore_ascii_case(s)), v => l.nth(usize::try_from(v.long()? - 1).or(fail(9))?) };
    hit.map(Obj::Book).ok_or_else(|| fault(9))
}
fn active(vm: &Vm) -> usize {
    vm.w.books[vm.book].active
}
fn selection(vm: &Vm) -> Rng {
    let s = active(vm);
    Rng { sheet: s, areas: vm.w.sheets[s].select.clone().filter(|l| !l.is_empty()).unwrap_or(vec![Area::one(0, 0)]), by: 'c' }
}
fn active_cell(vm: &Vm) -> (u32, u32) {
    let r = selection(vm);
    match vm.ui.at { Some((s, y, x)) if s == r.sheet && r.areas.iter().any(|a| a.has(y, x)) => (y, x), _ => (r.areas[0].r0, r.areas[0].c0) }
}
fn activate(vm: &mut Vm, s: usize) -> Res<()> {
    let b = vm.w.sheets[s].book;
    if vm.w.sheets[s].hidden > 0 {
        return bad("Activate method of Worksheet class failed: the sheet is hidden");
    }
    vm.book = b;
    if vm.w.books[b].active != s {
        vm.w.books[b].active = s;
        vm.w.books[b].dirty = true;
    }
    Ok(())
}
fn new_sheets(vm: &mut Vm, b: usize, a: &Args, from: Option<usize>) -> Res<Val> {
    let place = |vm: &Vm, v: Option<&Val>, after: usize| -> Res<Option<(usize, usize)>> {
        let Some(v) = v else { return Ok(None) };
        let Val::Obj(Obj::Sheet(s)) = v else { return fail(1004) };
        let b = vm.w.sheets[*s].book;
        Ok(vm.w.books[b].sheets.iter().position(|x| x == s).map(|i| (b, i + after)))
    };
    let spot = match place(vm, a.get(0, "before"), 0)? { None => place(vm, a.get(1, "after"), 1)?, x => x };
    let (book, mut at) = match (spot, from) {
        (Some(x), _) => x,
        // A copy without a place gets a workbook of its own.
        (None, Some(f)) => {
            let n = (1..).map(|n| format!("Book{n}")).find(|n| vm.w.books.iter().all(|b| b.name != *n)).unwrap();
            let nb = vm.w.blank(&n);
            let first = vm.w.books[nb].sheets[0];
            let s = vm.w.add_sheet(nb, 0, Some(f));
            drop_sheet(vm, first);
            vm.book = nb;
            vm.w.books[nb].active = s;
            return obj(Obj::Sheet(s));
        }
        (None, None) => (b, vm.w.books[b].sheets.iter().position(|s| *s == vm.w.books[b].active).unwrap_or(0)),
    };
    let n = if from.is_some() { 1 } else { a.long(2, "count", 1)? };
    if !(1..=1000).contains(&n) {
        return fail(1004);
    }
    let mut last = 0;
    for _ in 0..n {
        last = vm.w.add_sheet(book, at, from);
        at += 1;
    }
    if let Some(f) = from.filter(|f| vm.w.sheets[*f].book == book) {
        // Formulas that name their own sheet stay with the old one, as in Excel.
        let _ = f;
    }
    vm.book = book;
    vm.w.books[book].active = last;
    obj(Obj::Sheet(last))
}
fn drop_sheet(vm: &mut Vm, s: usize) {
    let b = vm.w.sheets[s].book;
    let i = vm.w.books[b].sheets.iter().position(|x| *x == s).unwrap_or(0);
    let name = vm.w.sheets[s].name.to_lowercase();
    vm.w.sheets[s].gone = true;
    vm.w.books[b].sheets.retain(|x| *x != s);
    vm.w.books[b].dirty = true;
    vm.w.each_formula(b, |t, _| if t.contains('!') { map_refs(t, |r| if r.sheet().is_some_and(|n| n.to_lowercase() == name) { Some("#REF!".into()) } else { Some(r.text()) }) } else { t.into() });
    let w = &mut vm.w;
    if w.books[b].active == s {
        let l = &w.books[b].sheets;
        let next = l[i.min(l.len() - 1)..].iter().chain(l[..i.min(l.len() - 1)].iter().rev()).copied().find(|s| w.sheets[*s].hidden == 0);
        w.books[b].active = next.unwrap_or(l[0]);
    }
}
fn rename(vm: &mut Vm, s: usize, n: &str) -> Res<()> {
    let b = vm.w.sheets[s].book;
    if n.is_empty() || n.chars().count() > 31 || n.contains(['\\', '/', '?', '*', '[', ']', ':']) || n.starts_with('\'') || n.ends_with('\'') {
        return bad("You typed an invalid name for a sheet or chart. Make sure that: the name that you type does not exceed 31 characters, does not contain any of the following characters: : \\ / ? * [ or ], and is not blank.");
    }
    if vm.w.find_sheet(b, n).is_some_and(|x| x != s) {
        return bad("That name is already taken. Try a different one.");
    }
    vm.w.rename(s, n);
    Ok(())
}
fn csv(vm: &mut Vm, s: usize, sep: char) -> String {
    let Some(a) = vm.w.sheets[s].used() else { return String::new() };
    let mut o = String::new();
    for r in 0..=a.r1 {
        let l: Vec<String> = (0..=a.c1).map(|c| { let t = text(vm, s, r, c); if t.contains([sep, '"', '\n', '\r']) { format!("\"{}\"", t.replace('"', "\"\"")) } else { t } }).collect();
        o += &l.join(&sep.to_string());
        o += "\r\n";
    }
    o
}
/// The file of a workbook, by its ending.
pub fn save_as(vm: &mut Vm, b: usize, name: &str) -> Vec<u8> {
    let low = name.to_lowercase();
    if low.ends_with(".csv") || low.ends_with(".txt") {
        let s = vm.w.books[b].active;
        return vba::bytes(&csv(vm, s, if low.ends_with(".csv") { ',' } else { '\t' }));
    }
    calc::all(vm);
    vm.w.save(b, low.ends_with(".xlsm") || low.ends_with(".xltm"))
}
/// Opens a workbook, or a text file with commas.
pub fn open(vm: &mut Vm, b: &[u8], name: &str) -> Res<usize> {
    if b.starts_with(b"PK") {
        return vm.w.open(b, name).or_else(|e| say(1004, e));
    }
    if b.starts_with(&[0xD0, 0xCF]) || b.contains(&0) {
        return bad(&format!("{name} is in the old .xls format, or not a workbook: save it as .xlsx or .xlsm first"));
    }
    let t = match std::str::from_utf8(b) { Ok(t) => t.trim_start_matches('\u{FEFF}').to_string(), Err(_) => b.iter().map(|b| vba::ansi(*b)).collect() };
    let n = vm.w.blank(name);
    let s = vm.w.books[n].sheets[0];
    let stem: String = name.rsplit_once('.').map_or(name, |x| x.0).chars().filter(|c| !"\\/?*[]:'".contains(*c)).take(31).collect();
    if !stem.is_empty() {
        vm.w.rename(s, &stem);
    }
    let sep = if name.to_lowercase().ends_with(".csv") || t.lines().next().is_some_and(|l| l.contains(',') && !l.contains('\t')) { ',' } else { '\t' };
    let (mut r, mut c, mut x, mut quote) = (0, 0, String::new(), false);
    let mut it = t.chars().peekable();
    while let Some(k) = it.next() {
        match k {
            '"' if quote && it.peek() == Some(&'"') => { x.push('"'); it.next(); }
            '"' if quote || x.is_empty() => quote = !quote,
            k if quote => x.push(k),
            k if k == sep || k == '\n' => {
                enter(vm, s, r, c, std::mem::take(&mut x).into(), How::Value)?;
                if k == sep { c += 1 } else { (r, c) = (r + 1, 0) }
                if r >= ROWS || c >= COLS { return bad("the file is larger than a sheet") }
            }
            '\r' => {}
            k => x.push(k),
        }
    }
    if !x.is_empty() {
        enter(vm, s, r, c, x.into(), How::Value)?;
    }
    Ok(n)
}
/// The old password hash of sheets: 16 bits, only good against mistakes.
fn hash(p: &str) -> String {
    let mut h = 0u16;
    for c in p.bytes().rev() {
        h = (h >> 14 & 1 | h << 1 & 0x7FFF) ^ c as u16;
    }
    h = (h >> 14 & 1 | h << 1 & 0x7FFF) ^ p.len() as u16 ^ 0xCE4B;
    format!("{h:04X}")
}

/// Names that stand alone: Range, Cells, ActiveSheet, Application.
pub fn host(vm: &mut Vm, n: &Name, a: Args) -> Res<Val> {
    match n.n {
        N::err => obj(Obj::Err),
        N::application => obj(Obj::App),
        _ => get(vm, &Obj::App, n, a),
    }
}
/// The sheet, or the workbook, that a module belongs to.
pub fn doc(vm: &mut Vm, n: &str) -> Res<Val> {
    let b = &vm.w.books[vm.home];
    if let Some(s) = b.sheets.iter().find(|s| vm.w.sheets[**s].code.eq_ignore_ascii_case(n)) {
        return obj(Obj::Sheet(*s));
    }
    obj(Obj::Book(vm.home))
}
fn function(vm: &mut Vm, f: F, a: Args, strict: bool) -> Res<Val> {
    let s = active(vm);
    let at = At {
        book: vm.book,
        sheet: s,
        r: 0,
        c: 0,
        arr: true,
        deep: 0,
        lets: vec![],
        calls: 0,
    };
    let l = a.v.into_iter().map(calc::from_val).collect();
    match calc::apply(vm, &at, f, l).and_then(|x| calc::to_val(vm, &at, x, matches!(f, F::index | F::offset | F::indirect))) {
        Ok(Val::Err(e)) | Err(e) if e == calc::UNKNOWN => say(438, format!("this use of a worksheet function is not supported ({e})")),
        Ok(Val::Err(_)) | Err(_) if strict => bad("Unable to get the property of the WorksheetFunction class: the function gives an error"),
        Err(e) => Ok(Val::Err(e)),
        Ok(Val::Empty) => Ok(Val::Double(0.0)),
        r => r.or_else(|e| Ok(Val::Err(e))),
    }
}

/// Reads a property or calls a method.
pub fn get(vm: &mut Vm, o: &Obj, n: &Name, a: Args) -> Res<Val> {
    match o {
        Obj::Nothing => fail(91),
        Obj::Range(r) => range_get(vm, r, n, a),
        Obj::App => app(vm, n, a),
        Obj::WsFn => match F::lookup_name(&n.s) { F::other => no(o, n), f => function(vm, f, a, true) },
        Obj::Sheet(s) => sheet_get(vm, *s, n, a),
        Obj::Book(b) => book_get(vm, *b, n, a),
        Obj::Err => Ok(match n.n {
            N::number => Val::Long(vm.err.0),
            N::description => vm.err.1.as_str().into(),
            N::source => if vm.err.2.is_empty() && vm.err.0 != 0 { "VBAProject".into() } else { vm.err.2.as_str().into() },
            N::clear => { vm.err = Default::default(); Val::Empty }
            N::raise => {
                let k = a.need(0, "number")?.long()?;
                let t = match a.get(2, "description") { Some(t) => t.text()?.to_string(), None => fault(k).0.1.to_string() };
                vm.err = (k, t.clone(), a.get(1, "source").map_or(Ok("".into()), |t| t.text())?.to_string());
                return say(k, t);
            }
            N::helpcontext | N::lastdllerror => Val::Long(0),
            N::helpfile => "".into(),
            _ => return no(o, n),
        }),
        Obj::Books => match n.n {
            N::count => Ok(vm.w.books.iter().filter(|b| !b.closed).count().into()),
            N::item => { let v = vm.plain(a.need(0, "index")?.clone())?; book_named(vm, &v).map(Val::Obj) }
            N::add => {
                let name = (1..).map(|n| format!("Book{n}")).find(|n| vm.w.books.iter().all(|b| b.name != *n)).unwrap();
                vm.book = vm.w.blank(&name);
                obj(Obj::Book(vm.book))
            }
            N::open => {
                let p = a.need(0, "filename")?.text()?;
                let real = vba::place(vm, &p)?;
                let name = real.file_name().map_or(String::new(), |n| n.to_string_lossy().into_owned());
                if let Some(b) = vm.w.books.iter().position(|b| !b.closed && b.name.eq_ignore_ascii_case(&name)) {
                    vm.book = b;
                    return obj(Obj::Book(b));
                }
                let bytes = vm.disk.read(&real).map_err(|_| crate::value::Fault(Box::new((1004, format!("Sorry, we couldn't find {p}. Is it possible it was moved, renamed or deleted?")))))?;
                let b = open(vm, &bytes, &name)?;
                vm.ui.paths.insert(b, vba::shown(&real));
                vm.book = b;
                obj(Obj::Book(b))
            }
            _ => no(o, n),
        },
        Obj::Sheets(b) => match n.n {
            N::count => Ok(vm.w.books[*b].sheets.len().into()),
            N::item => { let v = a.need(0, "index")?.clone(); sheet_named(vm, *b, &v).map(Val::Obj) }
            N::add => new_sheets(vm, *b, &a, None),
            N::parent => obj(Obj::Book(*b)),
            N::application => obj(Obj::App),
            N::select | N::printout => Ok(Val::Empty),
            _ => no(o, n),
        },
        Obj::Areas(r) => match n.n {
            N::count => Ok(r.areas.len().into()),
            N::item => { let i = a.need(0, "index")?.long()?; r.areas.get((i - 1) as usize).map_or(fail(9), |a| cells(r.sheet, vec![*a])) }
            _ => no(o, n),
        },
        Obj::Font(r) => {
            let on = |k: &'static str| look(vm, r, |s, x| s.font(x).kid(k).is_some_and(|k| !matches!(k.get("val"), Some("0" | "false" | "none"))).into());
            Ok(match n.n {
                N::bold => on("b"),
                N::italic => on("i"),
                N::strikethrough => on("strike"),
                N::underline => look(vm, r, |s, x| Val::Long(s.font(x).kid("u").map_or(NONE, |u| match u.get("val") { Some("double") => -4119, Some("singleAccounting") => 4, Some("doubleAccounting") => 5, Some("none") => NONE, _ => 2 }))),
                N::superscript | N::subscript => { let k = if n.n == N::superscript { "superscript" } else { "subscript" }; look(vm, r, |s, x| (s.font(x).kid("vertAlign").and_then(|v| v.get("val")) == Some(k)).into()) }
                N::size => look(vm, r, |s, x| s.font(x).kid("sz").and_then(|k| k.get("val")?.parse::<f64>().ok()).unwrap_or(11.0).into()),
                N::name => look(vm, r, |s, x| unescape(s.font(x).kid("name").and_then(|k| k.get("val")).unwrap_or("Calibri")).into()),
                N::fontstyle => match (on("b"), on("i")) { (Val::Bool(b), Val::Bool(i)) => match (b, i) { (true, true) => "Bold Italic", (true, _) => "Bold", (_, true) => "Italic", _ => "Regular" }.into(), _ => Val::Null },
                N::color => look(vm, r, |s, x| Val::Double(swap(s.colour(s.font(x).kid("color")).unwrap_or(0)) as f64)),
                N::colorindex => look(vm, r, |s, x| Val::Long(match s.colour(s.font(x).kid("color")) { None => -4105, Some(c) => palette_index(c) })),
                N::themecolor => look(vm, r, |s, x| s.font(x).kid("color").and_then(|c| c.get("theme")?.parse::<i32>().ok()).map_or(Val::Null, |t| Val::Long(t + 1))),
                N::tintandshade => Val::Double(0.0),
                N::parent => obj(Obj::Range(r.clone()))?,
                _ => return no(o, n),
            })
        }
        Obj::Fill(r) => Ok(match n.n {
            N::color => look(vm, r, |s, x| Val::Double(swap(s.fill(x).unwrap_or(0xFFFFFF)) as f64)),
            N::colorindex => look(vm, r, |s, x| Val::Long(s.fill(x).map_or(NONE, palette_index))),
            N::pattern => look(vm, r, |s, x| Val::Long(if s.fill(x).is_some() { 1 } else { NONE })),
            N::tintandshade => Val::Double(0.0),
            N::parent => obj(Obj::Range(r.clone()))?,
            _ => return no(o, n),
        }),
        Obj::Borders(r) => match n.n {
            N::item => obj(Obj::Border(r.clone(), a.need(0, "index")?.long()?)),
            N::count => Ok(Val::Long(6)),
            _ => get(vm, &Obj::Border(r.clone(), 9), n, a),
        },
        Obj::Border(r, i) => {
            let side = side(*i)?;
            let b = r.areas[0];
            // The cells at that edge.
            let b = match i { 8 => Area { r1: b.r0, ..b }, 9 => Area { r0: b.r1, ..b }, 7 => Area { c1: b.c0, ..b }, 10 => Area { c0: b.c1, ..b }, 11 => Area { c0: (b.c0 + 1).min(b.c1), ..b }, 12 => Area { r0: (b.r0 + 1).min(b.r1), ..b }, _ => b };
            let r = Rng { areas: vec![b], ..(**r).clone() };
            let style = move |s: &Styles, x: u32| s.border(x).kid(side).and_then(|k| k.get("style")).unwrap_or("none").to_string();
            Ok(match n.n {
                N::linestyle => look(vm, &r, |s, x| Val::Long(match &style(s, x)[..] { "none" => NONE, "dashed" | "mediumDashed" => -4115, "dotted" => -4118, "double" => -4119, "dashDot" | "mediumDashDot" => 4, "dashDotDot" | "mediumDashDotDot" => 5, "slantDashDot" => 13, _ => 1 })),
                N::weight => look(vm, &r, |s, x| Val::Long(match &style(s, x)[..] { "hair" => 1, "medium" | "mediumDashed" | "mediumDashDot" | "mediumDashDotDot" => -4138, "thick" | "double" => 4, _ => 2 })),
                N::color => look(vm, &r, |s, x| Val::Double(swap(s.colour(s.border(x).kid(side).and_then(|k| k.kid("color"))).unwrap_or(0)) as f64)),
                N::colorindex => look(vm, &r, |s, x| Val::Long(match s.colour(s.border(x).kid(side).and_then(|k| k.kid("color"))) { None if style(s, x) == "none" => NONE, None => -4105, Some(c) => palette_index(c) })),
                N::tintandshade => Val::Double(0.0),
                _ => return no(o, n),
            })
        }
        Obj::Valid(r) => match n.n {
            N::add => { validate(vm, r, Some(&a))?; Ok(Val::Empty) }
            N::modify => { validate(vm, r, Some(&a))?; Ok(Val::Empty) }
            N::delete => { validate(vm, r, None)?; Ok(Val::Empty) }
            N::type_ | N::formula1 => {
                let b = r.areas[0];
                let kinds = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
                let l = vm.w.sheets[r.sheet].part("dataValidations").and_then(Node::parse);
                let hit = l.as_ref().and_then(|l| l.kids.iter().find(|k| k.get("sqref").is_some_and(|s| s.split(' ').filter_map(Area::parse).any(|x| x.has(b.r0, b.c0)))));
                let Some(k) = hit else { return fail(1004) };
                Ok(if n.n == N::type_ { Val::Long(kinds.iter().position(|x| Some(*x) == k.get("type")).unwrap_or(0) as i32) } else { let f = k.kid("formula1").map_or(String::new(), |f| unescape(&f.text)); match f.strip_prefix('"').and_then(|f| f.strip_suffix('"')) { Some(q) => q.into(), None => format!("={f}").into() } })
            }
            _ => no(o, n),
        },
        Obj::Names(b) => match n.n {
            N::count => Ok(vm.w.books[*b].names.len().into()),
            N::item => {
                let v = vm.plain(a.need(0, "index")?.clone())?;
                let l = &vm.w.books[*b].names;
                let hit = match &v { Val::Str(s) => l.iter().find(|n| n.name.eq_ignore_ascii_case(s.rsplit('!').next().unwrap())), v => l.get((v.long()? - 1) as usize) };
                hit.map_or_else(|| bad("Application-defined or object-defined error: there is no such name"), |x| obj(Obj::Name(*b, x.name.as_str().into())))
            }
            N::add => {
                let name = a.need(0, "name")?.text()?;
                let to = match a.get(1, "refersto").or(a.get(9, "referstor1c1")).ok_or_else(|| fault(1004))?.clone() { Val::Obj(Obj::Range(r)) => full_name(vm, &r), v => { let t = v.text()?.to_string(); match t.strip_prefix('=') { Some(t) if a.get(9, "referstor1c1").is_some() => from_r1c1(t, 0, 0)?, Some(t) => t.into(), None if v.is_num() => t, None => format!("\"{}\"", t.replace('"', "\"\"")) } } };
                set_name(vm, *b, &name, to)?;
                obj(Obj::Name(*b, name))
            }
            N::parent => obj(Obj::Book(*b)),
            _ => no(o, n),
        },
        Obj::Name(b, k) => {
            let Some(i) = vm.w.books[*b].names.iter().position(|n| n.name.eq_ignore_ascii_case(k)) else { return fail(1004) };
            let t = vm.w.books[*b].names[i].text.clone();
            Ok(match n.n {
                N::name => vm.w.books[*b].names[i].name.as_str().into(),
                N::refersto | N::value | N::referstolocal => format!("={t}").into(),
                N::referstorange => { let s = vm.w.books[*b].active; obj(Obj::Range(Rc::new(find_range(vm, *b, s, &t)?)))? }
                N::delete => { vm.w.books[*b].names.remove(i); vm.w.books[*b].dirty = true; vm.w.version += 1; Val::Empty }
                N::visible => true.into(),
                N::parent => obj(Obj::Book(*b))?,
                _ => return no(o, n),
            })
        }
        Obj::Tables(s) => match n.n {
            N::count => Ok(vm.w.sheets[*s].tables.len().into()),
            N::item => {
                let v = vm.plain(a.need(0, "index")?.clone())?;
                let l = &vm.w.sheets[*s].tables;
                let i = match &v { Val::Str(k) => l.iter().position(|t| t.name.eq_ignore_ascii_case(k)), v => usize::try_from(v.long()? - 1).ok().filter(|i| *i < l.len()) };
                i.map_or(fail(9), |i| obj(Obj::Table(*s, i, 't', None)))
            }
            N::add => {
                let r = match a.get(1, "source").cloned() { Some(v) => as_range(vm, &v, *s)?, None => Rc::new(selection(vm)) };
                let b = if r.areas[0].size() == 1 { region(vm, &r) } else { r.areas[0] };
                if a.long(3, "xllistobjecthasheaders", 1)? == 2 {
                    return bad("ListObjects.Add without a heading row is not supported: pass xlYes");
                }
                if vm.w.sheets[*s].tables.iter().any(|t| t.area.meet(&b).is_some()) {
                    return bad("A table cannot overlap another table.");
                }
                let mut cols: Vec<String> = vec![];
                for c in b.c0..=b.c1 {
                    let t = text(vm, *s, b.r0, c);
                    let t = if t.is_empty() { format!("Column{}", c - b.c0 + 1) } else { t };
                    let k = if cols.iter().any(|x| x.eq_ignore_ascii_case(&t)) { (2..).map(|n| format!("{t}{n}")).find(|k| !cols.contains(k)).unwrap() } else { t };
                    put_cell(vm, *s, b.r0, c, k.as_str().into(), None);
                    cols.push(k);
                }
                vm.w.add_table(*s, b, cols);
                obj(Obj::Table(*s, vm.w.sheets[*s].tables.len() - 1, 't', None))
            }
            _ => no(o, n),
        },
        Obj::Table(s, t, k, i) => table_get(vm, o, (*s, *t, *k, *i), n, a),
        Obj::Sort(s) => {
            Ok(match n.n {
                N::sortfields => obj(Obj::Fields(*s))?,
                N::setrange => { let v = a.need(0, "rng")?.clone(); let r = as_range(vm, &v, *s)?; vm.ui.sorts.entry(*s).or_default().area = Some(r.areas[0]); Val::Empty }
                N::apply => {
                    let x = vm.ui.sorts.entry(*s).or_default().clone();
                    let area = x.area.ok_or_else(|| fault(1004))?;
                    let keys: Vec<(u32, bool)> = x.fields.iter().map(|f| (if x.right { f.0.r0 } else { f.0.c0 }, f.1)).collect();
                    sort(vm, *s, area, &keys, x.header, x.case, x.right)?;
                    Val::Empty
                }
                N::header => Val::Long(vm.ui.sorts.entry(*s).or_default().header),
                _ => return no(o, n),
            })
        }
        Obj::Fields(s) => match n.n {
            N::clear => { vm.ui.sorts.entry(*s).or_default().fields.clear(); Ok(Val::Empty) }
            N::add | N::add2 => {
                if a.get(1, "sorton").is_some_and(|v| v.long().is_ok_and(|v| v != 0)) || a.get(3, "customorder").is_some() {
                    return bad("sorting by colour or a custom list is not supported");
                }
                let v = a.need(0, "key")?.clone();
                let r = as_range(vm, &v, *s)?;
                let down = a.long(2, "order", 1)? == 2;
                vm.ui.sorts.entry(*s).or_default().fields.push((r.areas[0], down));
                obj(Obj::Quiet("SortField"))
            }
            N::count => Ok(vm.ui.sorts.entry(*s).or_default().fields.len().into()),
            _ => no(o, n),
        },
        Obj::Filter(s) => match n.n {
            N::range => { let a = filter_of(vm, *s).area.ok_or_else(|| fault(91))?; cells(*s, vec![a]) }
            N::showalldata => show_all(vm, *s).map(|_| Val::Empty),
            N::filtermode => Ok((!filter_of(vm, *s).fields.is_empty()).into()),
            N::applyfilter => apply_filter(vm, *s).map(|_| Val::Empty),
            N::sort => obj(Obj::Sort(*s)),
            _ => no(o, n),
        },
        Obj::Quiet(k) => {
            if *k == "Hyperlinks" && n.n == N::add {
                let v = a.need(0, "anchor")?.clone();
                let Val::Obj(Obj::Range(r)) = v else { return fail(13) };
                if let Some(t) = a.get(4, "texttodisplay") {
                    write(vm, &r, t.clone(), How::Value)?;
                }
                vm.note("Hyperlinks.Add writes the text but not the link".into());
            }
            Ok(match n.n {
                N::count => Val::Long(0),
                N::item if *k != "Window" => return fail(9),
                _ => Val::Obj(Obj::Quiet(k)),
            })
        }
        Obj::Inst(i) => {
            let prog = vm.prog.clone();
            let u = &prog.units[i.unit];
            if let Some(l) = u.procs.get(&*n.s) {
                let k = l.iter().copied().find(|k| !matches!(prog.procs[*k].sort, Kind::Let | Kind::Set)).ok_or_else(|| fault(450))?;
                return vm.call_vals(k, a.v, Some(i.clone()));
            }
            match u.fields.iter().position(|d| d.name.eq_ignore_ascii_case(&n.s)) { Some(k) => Ok(i.fields[k].borrow().clone()), None => fail(438) }
        }
        Obj::Coll(c) => coll_get(vm, o, c, n, a),
        Obj::Dict(d) => {
            let v0 = |vm: &mut Vm| -> Res<Val> { match a.need(0, "key")?.clone() { Val::Obj(Obj::Range(r)) => vm.plain(Val::Obj(Obj::Range(r))), v => Ok(v) } };
            Ok(match n.n {
                N::exists => { let k = v0(vm)?; d.borrow().at(&k)?.is_some().into() }
                N::item => {
                    let k = v0(vm)?;
                    let at = d.borrow().at(&k)?;
                    match at { Some(i) => d.borrow().items[i].as_ref().unwrap().1.clone(), None => { d.borrow_mut().set(k, Val::Empty)?; Val::Empty } }
                }
                N::add => {
                    let k = v0(vm)?;
                    if d.borrow().at(&k)?.is_some() {
                        return fail(457);
                    }
                    d.borrow_mut().set(k, a.need(1, "item")?.clone())?;
                    Val::Empty
                }
                N::count => d.borrow().len().into(),
                N::keys | N::items => {
                    let l: Vec<Val> = d.borrow().items.iter().flatten().map(|x| if n.n == N::keys { x.0.clone() } else { x.1.clone() }).collect();
                    match a.v.first() { Some(i) => l.get(i.long()? as usize).cloned().ok_or_else(|| fault(9))?, None => Val::array(l, 0) }
                }
                N::remove => { let k = v0(vm)?; if !d.borrow_mut().remove(&k)? { return say(32811, "Element not found") } Val::Empty }
                N::removeall => { d.borrow_mut().clear(); Val::Empty }
                N::comparemode => Val::Long(d.borrow().fold as i32),
                _ => return no(o, n),
            })
        }
        Obj::Regex(r) => r.borrow().get(n.n, &a),
        Obj::Fso => vba::fso(vm, n.n, &a),
        Obj::Stream(i) => vba::stream(vm, *i, n.n, &a),
    }
}
fn coll_get(vm: &mut Vm, o: &Obj, c: &Rc<RefCell<Coll>>, n: &Name, a: Args) -> Res<Val> {
    let (kind, base) = (c.borrow().kind, c.borrow().base);
    // A match has its parts under their names.
    if kind == "Match" {
        return c.borrow().items.iter().find(|x| x.0.as_deref() == Some(&*n.s)).map(|x| x.1.clone()).ok_or_else(|| fault(438));
    }
    let find = |v: &Val| -> Res<usize> {
        let c = c.borrow();
        if let Val::Str(s) = v && kind == "Collection" {
            return c.items.iter().position(|x| x.0.as_ref().is_some_and(|k| k.eq_ignore_ascii_case(s))).ok_or_else(|| fault(5));
        }
        let i = v.long()? as i64 - base as i64;
        usize::try_from(i).ok().filter(|i| *i < c.items.len()).ok_or_else(|| fault(if kind == "Collection" { 9 } else { 5 }))
    };
    let arg = |vm: &mut Vm, i: usize, name: &str| -> Res<Val> { let v = a.need(i, name)?.clone(); if matches!(v, Val::Obj(Obj::Range(_))) { vm.plain(v) } else { Ok(v) } };
    Ok(match n.n {
        N::count => c.borrow().items.len().into(),
        N::item => { let v = arg(vm, 0, "index")?; let i = find(&v)?; c.borrow().items[i].1.clone() }
        N::add => {
            let v = a.need(0, "item")?.clone();
            let key = match a.get(1, "key").cloned() { Some(k) => Some(match vm.plain(k)? { Val::Str(s) => s.to_string(), _ => return fail(13) }), None => None };
            if let Some(k) = &key && c.borrow().items.iter().any(|x| x.0.as_ref().is_some_and(|x| x.eq_ignore_ascii_case(k))) {
                return fail(457);
            }
            let at = match (a.get(2, "before"), a.get(3, "after")) { (Some(b), _) => find(b)?, (_, Some(b)) => find(b)? + 1, _ => c.borrow().items.len() };
            c.borrow_mut().items.insert(at, (key, v));
            if kind == "ArrayList" { (c.borrow().items.len() - 1).into() } else { Val::Empty }
        }
        N::remove if kind == "ArrayList" => {
            let v = a.need(0, "obj")?;
            let i = c.borrow().items.iter().position(|x| vba::before(&x.1, v).is_eq());
            if let Some(i) = i { c.borrow_mut().items.remove(i); }
            Val::Empty
        }
        N::remove | N::removeat => { let v = arg(vm, 0, "index")?; let i = find(&v)?; c.borrow_mut().items.remove(i); Val::Empty }
        N::clear => { c.borrow_mut().items.clear(); Val::Empty }
        N::contains => { let v = a.need(0, "item")?; c.borrow().items.iter().any(|x| vba::before(&x.1, v).is_eq()).into() }
        N::sort => { c.borrow_mut().items.sort_by(|x, y| vba::before(&x.1, &y.1)); Val::Empty }
        N::reverse => { c.borrow_mut().items.reverse(); Val::Empty }
        N::insert => { let i = a.need(0, "index")?.long()? as usize; if i > c.borrow().items.len() { return fail(9) } c.borrow_mut().items.insert(i, (None, a.need(1, "value")?.clone())); Val::Empty }
        N::toarray => Val::array(c.borrow().items.iter().map(|x| x.1.clone()).collect(), 0),
        _ => return no(o, n),
    })
}
fn full_name(vm: &Vm, r: &Rng) -> String {
    r.areas.iter().map(|a| format!("{}!{}", quoted(&vm.w.sheets[r.sheet].name), address(a, true, true))).collect::<Vec<_>>().join(",")
}
fn set_name(vm: &mut Vm, b: usize, n: &str, to: String) -> Res<()> {
    let n = n.rsplit('!').next().unwrap();
    if n.is_empty() || n.contains(' ') || n.starts_with(|c: char| c.is_ascii_digit()) || Area::parse(n).is_some() {
        return bad("The syntax of this name isn't correct.");
    }
    vm.w.set_name(b, n, to);
    Ok(())
}
fn validate(vm: &mut Vm, r: &Rng, a: Option<&Args>) -> Res<()> {
    let s = &mut vm.w.sheets[r.sheet];
    let mut l = s.part("dataValidations").and_then(Node::parse).unwrap_or(Node::new("dataValidations", &[]));
    let same = r.areas.iter().map(|a| a.name()).collect::<Vec<_>>().join(" ");
    for k in &mut l.kids {
        let old: Vec<Area> = k.get("sqref").unwrap_or("").split(' ').filter_map(Area::parse).collect();
        // What is left of the old places around the new one.
        let mut left = old;
        for x in &r.areas {
            left = left.iter().flat_map(|o| {
                let Some(m) = o.meet(x) else { return vec![*o] };
                let mut v = vec![];
                if o.r0 < m.r0 { v.push(Area { r1: m.r0 - 1, ..*o }) }
                if o.r1 > m.r1 { v.push(Area { r0: m.r1 + 1, ..*o }) }
                if o.c0 < m.c0 { v.push(Area { c1: m.c0 - 1, r0: m.r0, r1: m.r1, ..*o }) }
                if o.c1 > m.c1 { v.push(Area { c0: m.c1 + 1, r0: m.r0, r1: m.r1, ..*o }) }
                v
            }).collect();
        }
        k.set("sqref", Some(&left.iter().map(|a| a.name()).collect::<Vec<_>>().join(" ")));
    }
    l.kids.retain(|k| k.get("sqref") != Some(""));
    if let Some(a) = a {
        let kind = a.need(0, "type")?.long()?;
        let name = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"].get(kind as usize).ok_or_else(|| fault(1004))?;
        let op = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"].get((a.long(2, "operator", 1)? - 1) as usize).ok_or_else(|| fault(1004))?;
        let style = match a.long(1, "alertstyle", 1)? { 2 => "warning", 3 => "information", _ => "stop" };
        let mut k = Node::new("dataValidation", &[("type", name), ("errorStyle", style), ("allowBlank", "1"), ("showInputMessage", "1"), ("showErrorMessage", "1"), ("sqref", &same)]);
        if !matches!(kind, 0 | 3 | 7) {
            k.set("operator", Some(op));
        }
        for (i, f) in [(3, "formula1"), (4, "formula2")] {
            if let Some(v) = a.get(i, f) {
                let t = v.text()?;
                let t = match t.strip_prefix('=') { Some(t) => t.to_string(), None if kind == 3 => format!("\"{}\"", t.split(',').map(|p| p.trim()).collect::<Vec<_>>().join(",")), None => match read_date(&t).filter(|_| matches!(kind, 4 | 5) && parse(&t).is_none()) { Some(n) => crate::book::general(n), None => t.to_string() } };
                k.kids.push(Node { name: f.into(), text: escape(&t), ..Default::default() });
            }
        }
        l.kids.push(k);
    }
    l.set("count", Some(&l.kids.len().to_string()));
    let mut x = String::new();
    if !l.kids.is_empty() {
        l.write(&mut x);
    }
    s.set_part("dataValidations", x);
    Ok(())
}
fn side(i: i32) -> Res<&'static str> {
    Ok(match i { 7 | LEFT | 11 | -4131 | 1 => "left", 10 | -4152 | 2 => "right", 8 | -4160 | 12 | 3 => "top", 9 | -4107 | 4 => "bottom", 5 | 6 => "diagonal", _ => return fail(1004) })
}

fn table_get(vm: &mut Vm, o: &Obj, (s, t, k, i): (usize, usize, char, Option<u32>), n: &Name, a: Args) -> Res<Val> {
    if t >= vm.w.sheets[s].tables.len() {
        return fail(9);
    }
    let body = table_body(vm, s, t);
    let area = vm.w.sheets[s].tables[t].area;
    let one = |x: Option<Area>| x.map_or(obj(Obj::Nothing), |x| cells(s, vec![x]));
    let grow = |vm: &mut Vm, x: Area| { let t = &mut vm.w.sheets[s].tables[t]; (t.area, t.dirty) = (x, true); };
    Ok(match (k, i, n.n) {
        (_, _, N::parent) if k == 't' => obj(Obj::Sheet(s))?,
        ('t', _, N::name | N::displayname) => vm.w.sheets[s].tables[t].name.as_str().into(),
        ('t', _, N::range) | ('r' | 'c', Some(_), N::range) => obj(Obj::Range(Rc::new(table_range(vm, s, t, k, i)?)))?,
        ('t', _, N::databodyrange) => one(body)?,
        ('t', _, N::headerrowrange) => one(Some(Area { r1: area.r0, ..area }))?,
        ('t', _, N::totalsrowrange) => one(vm.w.sheets[s].tables[t].total.then_some(Area { r0: area.r1, ..area }))?,
        ('t', _, N::showtotals) => vm.w.sheets[s].tables[t].total.into(),
        ('t', _, N::showheaders) => vm.w.sheets[s].tables[t].head.into(),
        ('t', _, N::listrows) | ('t', _, N::listcolumns) => {
            let l = Obj::Table(s, t, if n.n == N::listrows { 'r' } else { 'c' }, None);
            if a.is_empty() { obj(l)? } else { return get(vm, &l, &Name::new("item"), a) }
        }
        ('t', _, N::sort) => obj(Obj::Sort(s))?,
        ('t', _, N::autofilter) => obj(Obj::Filter(s))?,
        ('t', _, N::showautofilter) => true.into(),
        ('t', _, N::tablestyle) => "TableStyleMedium2".into(),
        ('t', _, N::resize) => {
            let v = a.need(0, "range")?.clone();
            let r = as_range(vm, &v, s)?.areas[0];
            if r.r0 != area.r0 || r.meet(&area).is_none() {
                return bad("The table headers must remain in the same row, and the resulting table must overlap the original table.");
            }
            let cols = (r.c0..=r.c1).map(|c| { let t = text(vm, s, r.r0, c); if t.is_empty() { format!("Column{}", c - r.c0 + 1) } else { t } }).collect();
            vm.w.sheets[s].tables[t].cols = cols;
            grow(vm, r);
            Val::Empty
        }
        ('r' | 'c', None, N::count) => table_count(vm, s, t, k)?.try_into().map(Val::Long).unwrap_or(Val::Long(0)),
        ('r' | 'c', None, N::item) => {
            let v = vm.plain(a.need(0, "index")?.clone())?;
            let i = match &v { Val::Str(x) if k == 'c' => vm.w.sheets[s].tables[t].cols.iter().position(|c| c.eq_ignore_ascii_case(x)).map(|i| i as u32), v => u32::try_from(v.long()? - 1).ok() };
            i.filter(|i| *i < table_count(vm, s, t, k).unwrap_or(0)).map_or(fail(9), |i| obj(Obj::Table(s, t, k, Some(i))))?
        }
        ('r', None, N::add) => {
            let total = vm.w.sheets[s].tables[t].total as u32;
            let count = body.map_or(0, |b| b.rows());
            let at = match a.get(0, "position") { Some(p) => (p.long()? - 1).clamp(0, count as i32) as u32, None => count };
            let r = area.r0 + 1 + at;
            // The empty row of a new table is used first.
            if count > 0 {
                let below = area.r1 + 1 - total;
                let free = total == 0 && at == count && (area.c0..=area.c1).all(|c| !filled(&vm.w.sheets[s], below, c));
                if !free {
                    vm.w.insert(s, Area { r0: r, r1: r, ..area }, true, false).or_else(|e| say(1004, e))?;
                }
                grow(vm, Area { r1: area.r1 + 1, ..area });
                // Formulas and looks go on downwards.
                if at > 0 {
                    for c in area.c0..=area.c1 {
                        let x = vm.w.sheets[s].cell(r - 1, c).clone();
                        let f = x.f.map(|f| Formula::new(&moved(&f.text, 1, 0)));
                        let y = vm.w.sheets[s].at(r, c);
                        y.style = x.style;
                        if f.is_some() {
                            y.f = f;
                        }
                    }
                }
            } else {
                grow(vm, Area { r1: area.r1.max(area.r0 + 1), ..area });
            }
            vm.w.version += 1;
            obj(Obj::Table(s, t, 'r', Some(at)))?
        }
        ('c', None, N::add) => {
            let at = match a.get(0, "position") { Some(p) => (p.long()? - 1).clamp(0, area.cols() as i32) as u32, None => area.cols() };
            let c = area.c0 + at;
            if at < area.cols() || (area.r0..=area.r1).any(|r| filled(&vm.w.sheets[s], r, c)) {
                vm.w.insert(s, Area { c0: c, c1: c, ..area }, false, false).or_else(|e| say(1004, e))?;
            }
            let l = vm.w.sheets[s].tables[t].cols.clone();
            let name = (1..).map(|n| format!("Column{n}")).find(|n| !l.contains(n)).unwrap();
            put_cell(vm, s, area.r0, c, name.as_str().into(), None);
            vm.w.sheets[s].tables[t].cols.insert(at as usize, name);
            grow(vm, Area { c1: area.c1 + 1, ..area });
            obj(Obj::Table(s, t, 'c', Some(at)))?
        }
        ('r', Some(i), N::index) | ('c', Some(i), N::index) => Val::Long(i as i32 + 1),
        ('r', Some(i), N::delete) => {
            let r = area.r0 + vm.w.sheets[s].tables[t].head as u32 + i;
            if body.is_some_and(|b| b.rows() == 1) {
                clear(vm, &Rng { sheet: s, areas: vec![Area { r0: r, r1: r, ..area }], by: 'c' }, true, false);
                grow(vm, area);
            } else {
                vm.w.insert(s, Area { r0: r, r1: r, ..area }, true, true).or_else(|e| say(1004, e))?;
                grow(vm, Area { r1: area.r1 - 1, ..area });
            }
            Val::Empty
        }
        ('c', Some(i), N::name | N::value) => vm.w.sheets[s].tables[t].cols[i as usize].as_str().into(),
        ('c', Some(i), N::databodyrange) => one(body.map(|b| Area { c0: b.c0 + i, c1: b.c0 + i, ..b }))?,
        ('c', Some(i), N::delete) => {
            let c = area.c0 + i;
            vm.w.insert(s, Area { c0: c, c1: c, ..area }, false, true).or_else(|e| say(1004, e))?;
            vm.w.sheets[s].tables[t].cols.remove(i as usize);
            grow(vm, Area { c1: area.c1 - 1, ..area });
            Val::Empty
        }
        ('t', _, N::delete) => {
            vm.w.drop_table(s, t);
            clear(vm, &Rng { sheet: s, areas: vec![area], by: 'c' }, true, true);
            Val::Empty
        }
        ('t', _, N::unlist) => { vm.w.drop_table(s, t); Val::Empty }
        _ => return no(o, n),
    })
}

fn app(vm: &mut Vm, n: &Name, a: Args) -> Res<Val> {
    Ok(match n.n {
        N::range => { let s = active(vm); return range_of(vm, s, &a) }
        N::cells | N::rows | N::columns => { let s = active(vm); return sheet_get(vm, s, n, a) }
        N::activesheet => obj(Obj::Sheet(active(vm)))?,
        N::activeworkbook => obj(Obj::Book(vm.book))?,
        N::thisworkbook => obj(Obj::Book(vm.home))?,
        N::activecell => { let (r, c) = active_cell(vm); cells(active(vm), vec![Area::one(r, c)])? }
        N::selection => obj(Obj::Range(Rc::new(selection(vm))))?,
        N::sheets | N::worksheets | N::names => { let b = vm.book; return book_get(vm, b, n, a) }
        N::workbooks => if a.is_empty() { obj(Obj::Books)? } else { return get(vm, &Obj::Books, &Name::new("item"), a) },
        N::worksheetfunction => obj(Obj::WsFn)?,
        N::application => obj(Obj::App)?,
        N::intersect | N::union => {
            let mut l: Vec<Rc<Rng>> = vec![];
            for v in &a.v {
                match v { Val::Obj(Obj::Range(r)) => l.push(r.clone()), Val::Obj(Obj::Nothing) | Val::Missing => return fail(5), v => { let v = v.clone(); let s = active(vm); l.push(as_range(vm, &v, s)?) } }
            }
            let Some(first) = l.first().cloned() else { return fail(450) };
            if l.iter().any(|r| r.sheet != first.sheet) {
                return if n.n == N::union { bad("Method 'Union' of object '_Global' failed") } else { obj(Obj::Nothing) };
            }
            let mut o = first.areas.clone();
            for r in &l[1..] {
                if n.n == N::intersect {
                    o = meet(&o, &r.areas);
                    continue;
                }
                for x in &r.areas {
                    // Neighbours grow together.
                    if o.iter().any(|y| y.meet(x) == Some(*x)) {
                        continue;
                    }
                    match o.last_mut() {
                        Some(y) if (y.c0, y.c1) == (x.c0, x.c1) && y.r1 + 1 == x.r0 => y.r1 = x.r1,
                        Some(y) if (y.r0, y.r1) == (x.r0, x.r1) && y.c1 + 1 == x.c0 => y.c1 = x.c1,
                        _ => o.push(*x),
                    }
                }
            }
            if o.is_empty() { obj(Obj::Nothing)? } else { cells(first.sheet, o)? }
        }
        N::evaluate => { let s = active(vm); return evaluate(vm, s, &a) }
        N::run => {
            let name = a.need(0, "macro")?.text()?;
            let short = name.rsplit('!').next().unwrap().trim_matches('\'').to_string();
            let Some(i) = vm.prog.find(&short) else { return bad(&format!("Cannot run the macro '{name}'. The macro may not be available in this workbook or all macros may be disabled.")) };
            let mut l = vec![];
            for v in &a.v[1..] {
                l.push(v.clone());
            }
            return vm.call_vals(i, l, None);
        }
        N::inputbox => {
            let kind = a.long(7, "type", 2)?;
            let t = a.need(0, "prompt")?.text()?;
            let v = match vm.answers.pop_front() {
                Some(x) => Val::from(x),
                None => { vm.note(format!("InputBox \"{t}\" had no answer (give one with --answer)")); match a.get(2, "default") { Some(d) => d.clone(), None => return Ok(false.into()) } }
            };
            match kind { 8 => { let s = active(vm); obj(Obj::Range(as_range(vm, &v, s)?))? } 1 => v.to(&Type::Double)?, 4 => v.to(&Type::Bool)?, _ => v }
        }
        N::getopenfilename | N::getsaveasfilename => match vm.answers.pop_front() { Some(x) => x.into(), None => { vm.note(format!("{} had no answer (give a file with --answer)", n.s)); false.into() } },
        N::wait => true.into(),
        N::calculate | N::calculatefull | N::calculatefullrebuild => { vm.w.version += 1; Val::Empty }
        N::volatile | N::onkey | N::sendkeys | N::save | N::undo => Val::Empty,
        N::ontime => { vm.note("Application.OnTime starts nothing here".into()); Val::Empty }
        N::quit => return fail(-1),
        N::goto_ => {
            let v = a.need(0, "reference")?.clone();
            let s = active(vm);
            let r = as_range(vm, &v, s)?;
            activate(vm, r.sheet)?;
            return range_get(vm, &r, &Name::new("select"), Args::default());
        }
        N::name | N::caption | N::value => "Microsoft Excel".into(),
        N::version => "16.0".into(),
        N::username => "".into(),
        N::operatingsystem => "Windows (64-bit) NT 10.00".into(),
        N::pathseparator => "\\".into(),
        N::path | N::defaultfilepath | N::startuppath => "".into(),
        N::build => Val::Long(20000),
        N::hwnd => Val::Long(0),
        N::ready | N::visible | N::usercontrol => true.into(),
        N::interactive | N::screenupdating | N::displayalerts | N::displaystatusbar | N::displayformulabar | N::asktoupdatelinks | N::copyobjectswithcells | N::enableanimations => vm.ui.props.get(&*n.s).cloned().unwrap_or(true.into()),
        N::enableevents => vm.ui.events.into(),
        N::statusbar => vm.ui.props.get(&*n.s).cloned().unwrap_or(false.into()),
        N::calculation => vm.ui.props.get(&*n.s).cloned().unwrap_or(Val::Long(-4105)),
        N::referencestyle => Val::Long(1),
        N::cursor => Val::Long(-4143),
        N::cutcopymode => match &vm.ui.clip { Some((_, true)) => Val::Long(2), Some(_) => Val::Long(1), None => false.into() },
        N::caller => { return obj(Obj::Nothing) }
        N::activewindow | N::windows => obj(Obj::Quiet("Window"))?,
        N::displayscrollbars | N::displayfullscreen => false.into(),
        N::commandbars | N::autocorrect | N::errorcheckingoptions | N::vbe | N::addins | N::recentfiles | N::speech => obj(Obj::Quiet("Object"))?,
        N::decimalseparator => ".".into(),
        N::thousandsseparator => ",".into(),
        N::max | N::min | N::index => return function(vm, F::lookup_name(&n.s), a, false),
        N::international => match a.need(0, "index")?.long()? { 3 => ".", 4 => ",", 5 => ",", 17 => "/", 18 => ":", _ => "" }.into(),
        N::centimeterstopoints => (a.need(0, "")?.num()? * 72.0 / 2.54).into(),
        N::inchestopoints => (a.need(0, "")?.num()? * 72.0).into(),
        N::convertformula => {
            let (t, from, to) = (a.need(0, "formula")?.text()?, a.need(1, "fromreferencestyle")?.long()?, a.long(2, "toreferencestyle", 1)?);
            let (r, c) = active_cell(vm);
            let (eq, b) = t.strip_prefix('=').map_or(("", &t[..]), |b| ("=", b));
            format!("{eq}{}", match (from, to) { (1, -4150) => to_r1c1(b, r, c), (-4150, 1) => from_r1c1(b, r, c)?, _ => b.into() }).into()
        }
        _ => match F::lookup_name(&n.s) { F::other => return no(&Obj::App, n), f => return function(vm, f, a, false) },
    })
}
fn evaluate(vm: &mut Vm, s: usize, a: &Args) -> Res<Val> {
    let t = a.need(0, "name")?.text()?;
    let t = t.strip_prefix('=').unwrap_or(&t);
    let mut at = At {
        book: vm.w.sheets[s].book,
        sheet: s,
        r: 0,
        c: 0,
        arr: true,
        deep: 0,
        lets: vec![],
        calls: 0,
    };
    let Some(f) = calc::parse(t, &vm.w, at.book, s) else {
        return Ok(Val::Err(calc::VALUE));
    };
    match calc::eval(vm, &mut at, &f).and_then(|x| calc::to_val(vm, &at, x, true)) {
        Err(calc::UNKNOWN) => say(438, format!("{t} cannot be worked out here")),
        r => Ok(r.unwrap_or_else(Val::Err)),
    }
}
fn quiet(vm: &mut Vm, what: &'static str) -> Res<Val> {
    vm.note(format!("{what}: settings are accepted but not saved"));
    obj(Obj::Quiet(what))
}

fn book_get(vm: &mut Vm, b: usize, n: &Name, a: Args) -> Res<Val> {
    let o = Obj::Book(b);
    if vm.w.books[b].closed {
        return say(-2147221080, "Automation error: the workbook is closed");
    }
    let path = vm.ui.paths.get(&b).cloned().unwrap_or_default();
    Ok(match n.n {
        N::name => vm.w.books[b].name.as_str().into(),
        N::path => path.rsplit_once(['\\', '/']).map_or("", |x| x.0).into(),
        N::fullname => if path.is_empty() { vm.w.books[b].name.as_str().into() } else { path.into() },
        N::sheets | N::worksheets => { let l = Obj::Sheets(b); if a.is_empty() { obj(l)? } else { return get(vm, &l, &Name::new("item"), a) } }
        N::names => { let l = Obj::Names(b); if a.is_empty() { obj(l)? } else { return get(vm, &l, &Name::new("item"), a) } }
        N::activesheet => obj(Obj::Sheet(vm.w.books[b].active))?,
        N::activate => { vm.book = b; Val::Empty }
        N::codename => vm.w.books[b].code.as_str().into(),
        N::application | N::parent => obj(Obj::App)?,
        N::saved => (!vm.w.books[b].dirty && vm.w.books[b].sheets.iter().all(|s| !vm.w.sheets[*s].dirty)).into(),
        N::readonly | N::protectstructure => false.into(),
        N::hasvbproject_ => (!vm.w.books[b].mods.is_empty()).into(),
        N::date1904 => vm.w.books[b].date1904.into(),
        N::fileformat => Val::Long(if vm.w.books[b].name.to_lowercase().ends_with(".xlsm") { 52 } else { 51 }),
        N::save => {
            if b != vm.home && !path.is_empty() {
                store(vm, b, &path)?;
            }
            vm.ui.saved.insert(b);
            Val::Empty
        }
        N::saveas | N::savecopyas => {
            let mut p = a.need(0, "filename")?.text()?.to_string();
            let kind = match a.get(1, "fileformat") { Some(v) => v.long()?, None => 0 };
            let ext = match kind { 6 | 62 | 22 | 23 | 24 => ".csv", 52 => ".xlsm", -4158 | 20 | 42 => ".txt", 51 => ".xlsx", 0 => if vm.w.books[b].mods.is_empty() { ".xlsx" } else { ".xlsm" }, k => return bad(&format!("SaveAs with the file format {k} is not supported: only .xlsx, .xlsm, .csv and text")) };
            let low = p.to_lowercase();
            if ![".xlsx", ".xlsm", ".csv", ".txt"].iter().any(|e| low.ends_with(e)) {
                p += ext;
            }
            store(vm, b, &p)?;
            if n.n == N::saveas {
                let real = vba::place(vm, &p)?;
                vm.w.books[b].name = real.file_name().map_or(p.clone(), |n| n.to_string_lossy().into_owned());
                vm.ui.paths.insert(b, vba::shown(&real));
            }
            Val::Empty
        }
        N::close => {
            if a.get(0, "savechanges").is_some_and(|v| v.truth().unwrap_or(false)) && b != vm.home {
                let p = match a.get(1, "filename") { Some(p) => p.text()?.to_string(), None => path };
                if !p.is_empty() {
                    store(vm, b, &p)?;
                }
            }
            if b == vm.home {
                // Closing the workbook ends its macro.
                return fail(-1);
            }
            vm.w.books[b].closed = true;
            for s in vm.w.books[b].sheets.clone() {
                vm.w.sheets[s] = Sheet::closed(b);
            }
            if vm.book == b {
                vm.book = (0..vm.w.books.len()).rev().find(|b| !vm.w.books[*b].closed).unwrap_or(vm.home);
            }
            Val::Empty
        }
        N::windows => obj(Obj::Quiet("Window"))?,
        N::refreshall => { vm.note("RefreshAll: connections and pivot tables are not refreshed".into()); Val::Empty }
        N::protect | N::unprotect => { vm.note("protecting the structure of a workbook has no effect".into()); Val::Empty }
        N::printout | N::exportasfixedformat => return say(1004, "printing and PDF are not supported"),
        N::builtindocumentproperties | N::customdocumentproperties | N::styles | N::vbproject | N::connections | N::customviews | N::theme => return quiet(vm, "document properties"),
        _ => {
            let home = vm.home == b;
            return own(vm, home.then(|| vm.w.books[b].code.clone()), &o, n, a);
        }
    })
}
/// Calls what the module of a sheet or the workbook itself has.
fn own(vm: &mut Vm, code: Option<String>, o: &Obj, n: &Name, a: Args) -> Res<Val> {
    let prog = vm.prog.clone();
    let hit = code.and_then(|c| prog.units.iter().find(|u| u.name.eq_ignore_ascii_case(&c)));
    match hit.and_then(|u| u.procs.get(&*n.s)) { Some(l) => vm.call_vals(l[0], a.v, None), None => no(o, n) }
}
fn store(vm: &mut Vm, b: usize, p: &str) -> Res<()> {
    let real = vba::place(vm, p)?;
    let bytes = save_as(vm, b, &real.to_string_lossy());
    vm.disk.write(&real, &bytes).or_else(vba::io)
}

fn sheet_get(vm: &mut Vm, s: usize, n: &Name, a: Args) -> Res<Val> {
    let o = Obj::Sheet(s);
    if vm.w.sheets[s].gone {
        return say(-2147221080, "Automation error: the sheet was deleted");
    }
    let b = vm.w.sheets[s].book;
    let all = Rng { sheet: s, areas: vec![ALL], by: 'c' };
    Ok(match n.n {
        N::range => return range_of(vm, s, &a),
        N::cells => return part(vm, &all, 'c', &a),
        N::rows => return part(vm, &all, 'r', &a),
        N::columns => return part(vm, &all, 'k', &a),
        N::usedrange => cells(s, vec![vm.w.sheets[s].used().unwrap_or(Area::one(0, 0))])?,
        N::name => vm.w.sheets[s].name.as_str().into(),
        N::codename => vm.w.sheets[s].code.as_str().into(),
        N::index => (vm.w.books[b].sheets.iter().position(|x| *x == s).unwrap_or(0) + 1).into(),
        N::visible => Val::Long([-1, 0, 2][vm.w.sheets[s].hidden as usize]),
        N::type_ => Val::Long(-4167),
        N::parent => obj(Obj::Book(b))?,
        N::application => obj(Obj::App)?,
        N::activate | N::select => { activate(vm, s)?; Val::Empty }
        N::next | N::previous => {
            let l = &vm.w.books[b].sheets;
            let i = l.iter().position(|x| *x == s).unwrap_or(0);
            let t = if n.n == N::next { l.get(i + 1) } else { i.checked_sub(1).and_then(|i| l.get(i)) };
            obj(t.map_or(Obj::Nothing, |t| Obj::Sheet(*t)))?
        }
        N::delete => {
            let l = &vm.w.books[b].sheets;
            if l.iter().filter(|x| vm.w.sheets[**x].hidden == 0).count() < 2 && vm.w.sheets[s].hidden == 0 {
                return bad("A workbook must contain at least one visible worksheet.");
            }
            drop_sheet(vm, s);
            true.into()
        }
        N::copy => { new_sheets(vm, b, &a, Some(s))?; Val::Empty }
        N::move_ => {
            let at = |v: Option<&Val>, d: usize| match v { Some(Val::Obj(Obj::Sheet(x))) => Some((*x, d)), _ => None };
            let Some((x, d)) = at(a.get(0, "before"), 0).or(at(a.get(1, "after"), 1)) else { return bad("Move into a new workbook is not supported") };
            if vm.w.sheets[x].book != b {
                return bad("Move into another workbook is not supported: use Copy and Delete");
            }
            if x != s {
                let l = &mut vm.w.books[b].sheets;
                l.retain(|y| *y != s);
                let i = l.iter().position(|y| *y == x).unwrap_or(0) + d;
                l.insert(i, s);
                vm.w.books[b].dirty = true;
            }
            vm.w.books[b].active = s;
            vm.book = b;
            Val::Empty
        }
        N::protect => {
            let p = a.get(0, "password").map_or(Ok("".into()), |p| p.text())?;
            let pass = if p.is_empty() { String::new() } else { format!(" password=\"{}\"", hash(&p)) };
            vm.w.sheets[s].set_part("sheetProtection", format!("<sheetProtection{pass} sheet=\"1\" objects=\"1\" scenarios=\"1\"/>"));
            if a.get(4, "userinterfaceonly").is_some_and(|v| v.truth().unwrap_or(false)) { vm.ui.open.insert(s); } else { vm.ui.open.remove(&s); }
            Val::Empty
        }
        N::unprotect => {
            let p = a.get(0, "password").map_or(Ok("".into()), |p| p.text())?;
            let x = vm.w.sheets[s].part("sheetProtection").unwrap_or("").to_string();
            let has = |k: &str| x.split_once(&format!(" {k}=\"")).and_then(|x| x.1.split('"').next().map(|s| s.to_string()));
            if let Some(h) = has("password").filter(|h| *h != hash(&p)) {
                let _ = h;
                return bad("The password you supplied is not correct. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.");
            }
            if has("hashValue").is_some() {
                return bad("this sheet is protected with a kind of password that cannot be checked here: remove the protection in Excel first");
            }
            vm.w.sheets[s].set_part("sheetProtection", String::new());
            Val::Empty
        }
        N::protectcontents => vm.w.sheets[s].part("sheetProtection").is_some_and(|p| p.contains("sheet=\"1\"")).into(),
        N::autofiltermode => filter_of(vm, s).area.is_some().into(),
        N::filtermode => (!filter_of(vm, s).fields.is_empty()).into(),
        N::showalldata => {
            if filter_of(vm, s).fields.is_empty() {
                return bad("ShowAllData method of Worksheet class failed");
            }
            show_all(vm, s)?;
            Val::Empty
        }
        N::autofilter => obj(if filter_of(vm, s).area.is_some() { Obj::Filter(s) } else { Obj::Nothing })?,
        N::sort => obj(Obj::Sort(s))?,
        N::listobjects => { let l = Obj::Tables(s); if a.is_empty() { obj(l)? } else { return get(vm, &l, &Name::new("item"), a) } }
        N::names => obj(Obj::Names(b))?,
        N::calculate => { vm.w.version += 1; Val::Empty }
        N::evaluate => return evaluate(vm, s, &a),
        N::paste => {
            let Some((from, is_cut)) = vm.ui.clip.clone() else { return bad("Paste method of Worksheet class failed: nothing was copied") };
            let to = match a.get(0, "destination") { Some(v) => { let v = v.clone(); as_range(vm, &v, s)? } None => Rc::new(selection(vm)) };
            if is_cut { cut(vm, &from, &to)?; vm.ui.clip = None } else { paste(vm, &from, &to, -4104, 0, false, false)?; }
            Val::Empty
        }
        N::pastespecial => { let r = Rc::new(selection(vm)); return range_get(vm, &r, n, Args::default()) }
        N::enablecalculation | N::enableselection | N::displaypagebreaks | N::enableoutlining | N::enableautofilter => vm.ui.props.get(&*n.s).cloned().unwrap_or(true.into()),
        N::scrollarea => "".into(),
        N::standardwidth => default_size(&vm.w.sheets[s], true).into(),
        N::standardheight => default_size(&vm.w.sheets[s], false).into(),
        N::pagesetup => return quiet(vm, "PageSetup"),
        N::tab => return quiet(vm, "Tab"),
        N::outline => return quiet(vm, "Outline"),
        N::hyperlinks => return obj(Obj::Quiet("Hyperlinks")),
        N::shapes | N::chartobjects | N::comments | N::pivottables | N::querytables | N::hpagebreaks | N::vpagebreaks | N::customproperties => { vm.note(format!("{}: seen as empty", n.s)); obj(Obj::Quiet("Object"))? }
        N::printout | N::printpreview | N::exportasfixedformat => return say(1004, "printing and PDF are not supported"),
        _ => {
            let code = (b == vm.home).then(|| vm.w.sheets[s].code.clone());
            return own(vm, code, &o, n, a);
        }
    })
}
/// Width of columns in characters, height of rows in points, where nothing else is set.
fn default_size(s: &Sheet, wide: bool) -> f64 {
    let p = s.part("sheetFormatPr").unwrap_or("");
    let n = |k: &str| p.split_once(&format!("{k}=\"")).and_then(|x| x.1.split('"').next()?.parse::<f64>().ok());
    if wide { n("defaultColWidth").map_or(8.43, chars) } else { n("defaultRowHeight").unwrap_or(15.0) }
}
/// From the width in the file, which has a margin.
fn chars(w: f64) -> f64 {
    let px = (w * 7.0).round();
    (if px <= 12.0 { px / 12.0 } else { (px - 5.0) / 7.0 } * 100.0).round() / 100.0
}
fn width(s: &Sheet, c: u32) -> f64 {
    match s.col(c) { Some(c) if c.hidden => 0.0, Some(Col { width: Some(w), .. }) => chars(*w), _ => default_size(s, true) }
}
use crate::book::Col;
fn height(s: &Sheet, r: u32) -> f64 {
    match s.info.get(&r) { Some(i) if i.hidden => 0.0, Some(i) => i.height.unwrap_or(default_size(s, false)), None => default_size(s, false) }
}
fn points(s: &Sheet, a: &Area, wide: bool) -> f64 {
    if wide { (a.c0..=a.c1).map(|c| { let w = width(s, c); if w == 0.0 { 0.0 } else { (w * 7.0 + 5.0).round() * 0.75 } }).sum() } else { (a.r0..=a.r1).map(|r| height(s, r)).sum() }
}

fn range_get(vm: &mut Vm, r: &Rc<Rng>, n: &Name, a: Args) -> Res<Val> {
    let s = r.sheet;
    if vm.w.sheets[s].gone {
        return say(-2147221080, "Automation error: the sheet was deleted");
    }
    let b = r.areas[0];
    let me = || obj(Obj::Range(r.clone()));
    let first = Rng { sheet: s, areas: vec![b], by: 'c' };
    let each = |f: &dyn Fn(&Area) -> Res<Area>, how: char| -> Res<Val> { by(s, r.areas.iter().map(f).collect::<Res<_>>()?, how) };
    let grid = |vm: &mut Vm, f: &dyn Fn(&mut Vm, u32, u32) -> Val| -> Res<Val> {
        if b.size() == 1 {
            return Ok(f(vm, b.r0, b.c0));
        }
        if b.size() > 40_000_000 {
            return say(7, "Out of memory: this reads a whole sheet");
        }
        let l = (b.c0..=b.c1).flat_map(|c| (b.r0..=b.r1).map(move |r| (r, c))).collect::<Vec<_>>();
        Ok(Val::grid(b.rows() as usize, b.cols() as usize, l.into_iter().map(|(r, c)| f(vm, r, c)).collect()))
    };
    let align = |vm: &Vm, k: &'static str, or: i32| look(vm, r, |s, x| Val::Long(match s.align(x, k) { Some("center") => -4108, Some("left") => -4131, Some("right") => -4152, Some("top") => -4160, Some("bottom") => -4107, Some("justify") => -4130, Some("distributed") => -4117, Some("fill") => 5, Some("centerContinuous") => 7, Some("general") => 1, _ => or }));
    Ok(match n.n {
        N::value => return if a.get(0, "rangevaluedatatype").is_some_and(|v| v.long().is_ok_and(|v| v != 10)) { fail(1004) } else { value(vm, r, false) },
        N::value2 => return value(vm, r, true),
        N::cells => return part(vm, &first, 'c', &a),
        N::item => return if r.by == 'c' || a.v.len() > 1 { part(vm, &first, 'c', &a) } else { part(vm, &first, r.by, &a) },
        N::rows => return if a.is_empty() { by(s, r.areas.clone(), 'r') } else { part(vm, &first, 'r', &a) },
        N::columns => return if a.is_empty() { by(s, r.areas.clone(), 'k') } else { part(vm, &first, 'k', &a) },
        N::range => {
            // Counted from the first cell of this one.
            let shift = |x: Rc<Rng>, was: &Val| -> Res<Rc<Rng>> { if matches!(was, Val::Str(_)) { Ok(Rc::new(Rng { sheet: s, areas: x.areas.iter().map(|x| offset(x, b.r0 as i64, b.c0 as i64)).collect::<Res<_>>()?, by: 'c' })) } else { Ok(x) } };
            let mut l = Args::default();
            for v in &a.v {
                let x = as_range(vm, v, s)?;
                l.v.push(Val::Obj(Obj::Range(shift(x, v)?)));
            }
            return range_of(vm, s, &l);
        }
        N::row => Val::Long(b.r0 as i32 + 1),
        N::column => Val::Long(b.c0 as i32 + 1),
        N::count | N::countlarge => {
            let n: u64 = r.areas.iter().map(|a| match r.by { 'r' => a.rows() as u64, 'k' => a.cols() as u64, _ => a.size() }).sum();
            if n > i32::MAX as u64 { if n_is(n_large(&n), true) { Val::Big(n as i64) } else { return fail(6) } } else { Val::Long(n as i32) }
        }
        N::address | N::addresslocal => {
            let on = |i: usize, k: &str| a.get(i, k).map_or(Ok(true), |v| v.truth());
            let (row, col) = (on(0, "rowabsolute")?, on(1, "columnabsolute")?);
            let r1c1 = a.long(2, "referencestyle", 1)? == -4150;
            let ext = a.get(3, "external").map_or(Ok(false), |v| v.truth())?;
            let pre = if ext { let q = quoted(&vm.w.sheets[s].name); let book = &vm.w.books[vm.w.sheets[s].book].name; if q.starts_with('\'') || !book.chars().all(|c| c.is_alphanumeric() || c == '.' || c == '_') { format!("'[{book}]{}'!", vm.w.sheets[s].name.replace('\'', "''")) } else { format!("[{book}]{q}!") } } else { String::new() };
            r.areas.iter().map(|x| { let t = address(x, row, col); if r1c1 { to_r1c1(&t, 0, 0) } else { t } }).enumerate().map(|(i, t)| if i == 0 { format!("{pre}{t}") } else { t }).collect::<Vec<_>>().join(",").into()
        }
        N::offset => {
            let (dr, dc) = (a.long(0, "rowoffset", 0)? as i64, a.long(1, "columnoffset", 0)? as i64);
            return each(&|x| offset(x, dr, dc), r.by);
        }
        N::resize => {
            let (h, w) = (a.long(0, "rowsize", b.rows() as i32)?, a.long(1, "columnsize", b.cols() as i32)?);
            if h < 1 || w < 1 || b.r0 as i64 + h as i64 > ROWS as i64 || b.c0 as i64 + w as i64 > COLS as i64 {
                return bad("Application-defined or object-defined error");
            }
            cells(s, vec![Area { r1: b.r0 + h as u32 - 1, c1: b.c0 + w as u32 - 1, ..b }])?
        }
        N::entirerow => by(s, merge_lines(&r.areas, true), 'r')?,
        N::entirecolumn => by(s, merge_lines(&r.areas, false), 'k')?,
        N::end => cells(s, vec![end(vm, r, a.need(0, "direction")?.long()?)?])?,
        N::currentregion => cells(s, vec![region(vm, r)])?,
        N::worksheet | N::parent => obj(Obj::Sheet(s))?,
        N::application => obj(Obj::App)?,
        N::areas => {
            let l = Obj::Areas(r.clone());
            if a.is_empty() {
                obj(l)?
            } else {
                return get(vm, &l, &Name::new("item"), a);
            }
        }
        N::text => {
            let t = text(vm, s, b.r0, b.c0);
            for x in &r.areas {
                for i in x.r0..=x.r1.min(x.r0 + 5000) {
                    for c in x.c0..=x.c1.min(x.c0 + 50) {
                        if text(vm, s, i, c) != t {
                            return Ok(Val::Null);
                        }
                    }
                }
            }
            t.into()
        }
        N::formula | N::formulalocal => return grid(vm, &|vm, r, c| formula(vm, s, r, c)),
        N::formula2 => {
            return grid(
                vm,
                &|vm, r, c| match calc::own(vm.w.sheets[s].cell(r, c), r, c) {
                    // Formulas of the old kind take one value of many, which @ says here.
                    Some(f)
                        if !f.spill
                            && f.array.get().is_none()
                            && matches!(calc::parse(&f.text, &vm.w, vm.w.sheets[s].book, s), Some(x @ (Fx::Call(..) | Fx::Ref(..))) if x.wide()) =>
                    {
                        format!("=@{}", f.text).into()
                    }
                    _ => formula(vm, s, r, c),
                },
            );
        }
        N::formular1c1 | N::formular1c1local | N::formula2r1c1 => {
            return grid(
                vm,
                &|vm, r, c| match calc::own(vm.w.sheets[s].cell(r, c), r, c) {
                    Some(f) => format!("={}", to_r1c1(&f.text, r, c)).into(),
                    None => formula(vm, s, r, c),
                },
            );
        }
        N::formulaarray => formula(vm, s, b.r0, b.c0),
        N::hasformula | N::hasarray => {
            let sheet = &vm.w.sheets[s];
            let hit = |r: u32, c: u32| {
                calc::own(sheet.cell(r, c), r, c)
                    .is_some_and(|f| n.n == N::hasformula || !f.spill && f.array.get().is_some())
            };
            let count: u64 = r
                .areas
                .iter()
                .filter_map(|a| sheet.clip(a))
                .map(|a| {
                    (a.r0..=a.r1)
                        .map(|r| (a.c0..=a.c1).filter(|c| hit(r, *c)).count() as u64)
                        .sum::<u64>()
                })
                .sum();
            if count == 0 {
                false.into()
            } else if count == r.areas.iter().map(|a| a.size()).sum::<u64>() {
                true.into()
            } else {
                Val::Null
            }
        }
        N::numberformat | N::numberformatlocal => look(vm, r, |s, x| Val::Str(s.code(x).clone())),
        N::font => obj(Obj::Font(r.clone()))?,
        N::interior => obj(Obj::Fill(r.clone()))?,
        N::borders => match a.get(0, "index") { Some(i) => obj(Obj::Border(r.clone(), i.long()?))?, None => obj(Obj::Borders(r.clone()))? },
        N::validation => obj(Obj::Valid(r.clone()))?,
        N::horizontalalignment => align(vm, "horizontal", 1),
        N::verticalalignment => align(vm, "vertical", -4107),
        N::wraptext | N::shrinktofit => { let k = if n.n == N::wraptext { "wrapText" } else { "shrinkToFit" }; look(vm, r, |s, x| matches!(s.align(x, k), Some("1" | "true")).into()) }
        N::indentlevel | N::orientation => { let k = if n.n == N::indentlevel { "indent" } else { "textRotation" }; look(vm, r, |s, x| Val::Long(s.align(x, k).and_then(|v| v.parse().ok()).unwrap_or(if k == "indent" { 0 } else { -4128 }))) }
        N::locked => look(vm, r, |s, x| s.locked(x).into()),
        N::formulahidden => false.into(),
        N::hidden => {
            let sheet = &vm.w.sheets[s];
            if b.full_cols() { sheet.col(b.c0).is_some_and(|c| c.hidden).into() } else if b.full_rows() { hidden_row(sheet, b.r0).into() } else { return bad("Unable to get the Hidden property of the Range class") }
        }
        N::columnwidth => { let sheet = &vm.w.sheets[s]; let w = width(sheet, b.c0); if (b.c0..=b.c1.min(b.c0 + 300)).any(|c| width(sheet, c) != w) { Val::Null } else { w.into() } }
        N::rowheight => { let sheet = &vm.w.sheets[s]; let h = height(sheet, b.r0); if (b.r0..=b.r1.min(b.r0 + 5000)).any(|r| height(sheet, r) != h) { Val::Null } else { h.into() } }
        N::width => points(&vm.w.sheets[s], &b, true).into(),
        N::height => points(&vm.w.sheets[s], &b, false).into(),
        N::left => if b.c0 == 0 { 0.0.into() } else { points(&vm.w.sheets[s], &Area { r0: 0, r1: 0, c0: 0, c1: b.c0 - 1 }, true).into() },
        N::top => if b.r0 == 0 { 0.0.into() } else { points(&vm.w.sheets[s], &Area { r0: 0, r1: b.r0 - 1, c0: 0, c1: 0 }, false).into() },
        N::mergecells => { let l = &vm.w.sheets[s].merges; if l.iter().any(|m| m.meet(&b) == Some(b)) { true.into() } else if l.iter().any(|m| m.meet(&b).is_some()) { Val::Null } else { false.into() } }
        N::mergearea => { let m = vm.w.sheets[s].merges.iter().find(|m| m.has(b.r0, b.c0)).copied().unwrap_or(Area::one(b.r0, b.c0)); cells(s, vec![m])? }
        N::merge => {
            allowed(vm, r)?;
            let across = a.get(0, "across").map_or(Ok(false), |v| v.truth())?;
            for x in &r.areas {
                let l: Vec<Area> = if across { (x.r0..=x.r1).map(|r| Area { r0: r, r1: r, ..*x }).collect() } else { vec![*x] };
                for m in l {
                    vm.w.sheets[s].merges.retain(|o| o.meet(&m).is_none());
                    if m.size() < 2 {
                        continue;
                    }
                    // Only the first value stays.
                    let hit = (m.r0..=m.r1).flat_map(|r| (m.c0..=m.c1).map(move |c| (r, c))).find(|(r, c)| filled(&vm.w.sheets[s], *r, *c));
                    let keep = hit.map(|(r, c)| vm.w.sheets[s].cell(r, c).clone());
                    clear(vm, &Rng { sheet: s, areas: vec![m], by: 'c' }, true, false);
                    if let Some(x) = keep {
                        put_cell(vm, s, m.r0, m.c0, x.v, x.f);
                    }
                    vm.w.sheets[s].merges.push(m);
                }
            }
            vm.w.sheets[s].dirty = true;
            Val::Empty
        }
        N::unmerge => { allowed(vm, r)?; vm.w.sheets[s].merges.retain(|m| r.areas.iter().all(|a| a.meet(m).is_none())); vm.w.sheets[s].dirty = true; Val::Empty }
        N::select | N::activate => {
            if vm.book != vm.w.sheets[s].book || active(vm) != s {
                return bad(&format!("{} method of Range class failed: its sheet is not the active one", if n.n == N::select { "Select" } else { "Activate" }));
            }
            let sel = selection(vm);
            if n.n == N::activate && sel.areas.iter().any(|x| x.has(b.r0, b.c0)) {
                vm.ui.at = Some((s, b.r0, b.c0));
            } else {
                vm.w.sheets[s].select = Some(r.areas.clone());
                vm.ui.at = None;
            }
            true.into()
        }
        N::show | N::dirty | N::speak | N::calculate | N::clearcomments | N::clearnotes | N::clearhyperlinks | N::clearoutline | N::group | N::ungroup => { if matches!(n.n, N::group | N::ungroup) { vm.note("grouping rows and columns is not saved".into()) } Val::Empty }
        N::clear | N::clearcontents | N::clearformats => {
            allowed(vm, r)?;
            let used = vm.w.sheets[s].used();
            clear(vm, r, n.n != N::clearformats, n.n != N::clearcontents);
            if n.n != N::clearformats && used.is_some_and(|u| r.areas.iter().any(|a| a.meet(&u).is_some())) {
                vm.changed(r)?;
            }
            true.into()
        }
        N::delete | N::insert => {
            let delete = n.n == N::delete;
            allowed(vm, r)?;
            let shift = a.long(0, "shift", 0)?;
            let down = if b.full_rows() { true } else if b.full_cols() { false } else { match shift { UP | DOWN => true, LEFT | RIGHT => false, _ => b.rows() <= b.cols() } };
            let clip = vm.ui.clip.clone().filter(|_| !delete);
            let mut l = r.areas.clone();
            l.sort_by_key(|a| std::cmp::Reverse((a.r0, a.c0)));
            if let Some((c, false)) = &clip {
                // Copied cells go in as many as they are.
                let c = c.areas[0];
                l = vec![Area { r1: (b.r0 + c.rows() - 1).max(b.r1), c1: (b.c0 + c.cols() - 1).max(b.c1), ..b }];
            }
            for x in &l {
                vm.w.insert(s, *x, down, delete).or_else(|e| say(1004, e))?;
            }
            if let Some((c, false)) = clip {
                let from = Rng { areas: c.areas.iter().map(|x| if c.sheet == s { crate::book::shifted(*x, &l[0], down, false).unwrap_or(*x) } else { *x }).collect(), ..(*c).clone() };
                paste(vm, &from, &Rng { sheet: s, areas: vec![l[0]], by: 'c' }, -4104, 0, false, false)?;
            }
            true.into()
        }
        N::copy | N::cut => {
            let is_cut = n.n == N::cut;
            match a.get(0, "destination").cloned() {
                Some(v) => { let to = as_range(vm, &v, s)?; allowed(vm, &to)?; if is_cut { cut(vm, r, &to)? } else { paste(vm, r, &to, -4104, 0, false, false)?; } }
                None => vm.ui.clip = Some((r.clone(), is_cut)),
            }
            true.into()
        }
        N::pastespecial => {
            let Some((from, _)) = vm.ui.clip.clone() else { return bad("PasteSpecial method of Range class failed: nothing was copied") };
            allowed(vm, r)?;
            let on = |i: usize, k: &str| a.get(i, k).map_or(Ok(false), |v| v.truth());
            let done = paste(vm, &from, r, a.long(0, "paste", -4104)?, a.long(1, "operation", NONE)?, on(2, "skipblanks")?, on(3, "transpose")?)?;
            if active(vm) == s {
                vm.w.sheets[s].select = Some(done.areas.clone());
            }
            true.into()
        }
        N::find => {
            find_args(vm, &a, 3)?;
            if let Some(v) = a.get(2, "lookin") { vm.ui.find.formulas = v.long()? == -4123 }
            vm.ui.find.back = a.long(5, "searchdirection", 1)? == 2;
            vm.ui.find.case = a.get(6, "matchcase").map_or(Ok(false), |v| v.truth())?;
            let at = match a.get(1, "after") { Some(Val::Obj(Obj::Range(x))) => Some((x.areas[0].r0, x.areas[0].c0)), _ => None };
            let back = vm.ui.find.back;
            return search(vm, r, at, back);
        }
        N::findnext | N::findprevious => {
            let at = match a.get(0, "after") { Some(Val::Obj(Obj::Range(x))) => Some((x.areas[0].r0, x.areas[0].c0)), Some(Val::Obj(Obj::Nothing)) => return fail(1004), _ => None };
            return search(vm, r, at, n.n == N::findprevious);
        }
        N::replace => {
            allowed(vm, r)?;
            find_args(vm, &a, 2)?;
            let with = { let v = a.need(1, "replacement")?.clone(); vm.plain(v)?.text()? };
            vm.ui.find.case = a.get(4, "matchcase").map_or(Ok(false), |v| v.truth())?;
            let f = Find { formulas: true, ..vm.ui.find.clone() };
            let mut hit = vec![];
            for x in r.areas.iter().filter_map(|a| vm.w.sheets[s].clip(a)).collect::<Vec<_>>() {
                for i in x.r0..=x.r1 {
                    for c in x.c0..=x.c1 {
                        if !filled(&vm.w.sheets[s], i, c) && !f.what.is_empty() || !matches(vm, s, i, c, &f) {
                            continue;
                        }
                        let t = formula(vm, s, i, c).text()?;
                        let new = if f.whole { with.to_string() } else { swap_text(&t, &f.what, &with, f.case) };
                        if new != *t {
                            enter(vm, s, i, c, new.into(), How::Value)?;
                            hit.push(Area::one(i, c));
                        }
                    }
                }
            }
            if !hit.is_empty() {
                vm.changed(&Rc::new(Rng { sheet: s, areas: hit, by: 'c' }))?;
            }
            true.into()
        }
        N::sort => {
            let area = if b.size() == 1 { region(vm, r) } else { b };
            let right = a.long(10, "orientation", 1)? == 2;
            let mut keys = vec![];
            for (i, k, j, o) in [(0, "key1", 1, "order1"), (2, "key2", 4, "order2"), (5, "key3", 6, "order3")] {
                if let Some(v) = a.get(i, k).cloned() {
                    let x = as_range(vm, &v, s)?.areas[0];
                    keys.push((if right { x.r0 } else { x.c0 }, a.long(j, o, 1)? == 2));
                }
            }
            if keys.is_empty() {
                keys.push((if right { area.r0 } else { area.c0 }, a.long(1, "order1", 1)? == 2));
            }
            let case = a.get(9, "matchcase").map_or(Ok(false), |v| v.truth())?;
            sort(vm, s, area, &keys, a.long(7, "header", 2)?, case, right)?;
            true.into()
        }
        N::autofilter => {
            let table = vm.w.sheets[s].tables.iter().find(|t| t.area.has(b.r0, b.c0)).map(|t| Area { r1: t.area.r1 - t.total as u32, ..t.area });
            let area = table.unwrap_or(if b.size() == 1 { region(vm, r) } else { b });
            let has = filter_of(vm, s).area;
            let Some(field) = a.get(0, "field") else {
                if has.is_some() { drop_filter(vm, s)? } else { filter_of(vm, s).area = Some(area); apply_filter(vm, s)? }
                return Ok(true.into());
            };
            let field = field.long()?;
            let same = has.is_some_and(|h| h.has(b.r0, b.c0) || h == area);
            if !same {
                if has.is_some() { drop_filter(vm, s)? }
                filter_of(vm, s).area = Some(area);
            }
            let area = filter_of(vm, s).area.unwrap();
            if field < 1 || field as u32 > area.cols() {
                return bad("AutoFilter method of Range class failed");
            }
            let mut l = vec![];
            for (i, k) in [(1, "criteria1"), (3, "criteria2")] {
                match a.get(i, k).cloned() { Some(Val::Arr(x)) => l.extend(x.items.iter().cloned()), Some(v) => l.push(vm.plain(v)?), None => {} }
            }
            let op = a.long(2, "operator", 1)?;
            let f = filter_of(vm, s);
            if l.is_empty() { f.fields.remove(&(field as u32 - 1)); } else { f.fields.insert(field as u32 - 1, (l, op)); }
            apply_filter(vm, s)?;
            true.into()
        }
        N::removeduplicates => {
            allowed(vm, r)?;
            let mut area = if b.size() == 1 { region(vm, r) } else { b };
            let Some(x) = vm.w.sheets[s].clip(&area) else { return Ok(Val::Empty) };
            area = x;
            let cols: Vec<u32> = match a.get(0, "columns") { Some(Val::Arr(l)) => l.items.iter().map(|v| Ok(area.c0 + v.long()? as u32 - 1)).collect::<Res<_>>()?, Some(v) => vec![area.c0 + v.long()? as u32 - 1], None => (area.c0..=area.c1).collect() };
            let head = a.long(1, "header", 2)? == 1;
            let mut seen = HashSet::new();
            let from = area.r0 + head as u32;
            let mut keep = vec![];
            for i in from..=area.r1 {
                let key: Vec<String> = cols.iter().map(|c| text(vm, s, i, *c).to_lowercase()).collect();
                if seen.insert(key) {
                    keep.push((area.c0..=area.c1).map(|c| vm.w.sheets[s].cell(i, c).clone()).collect::<Vec<_>>());
                }
            }
            for i in from..=area.r1 {
                let row = keep.get((i - from) as usize);
                for c in area.c0..=area.c1 {
                    match row.map(|r| r[(c - area.c0) as usize].clone()) { Some(x) => { let y = vm.w.sheets[s].at(i, c); *y = x } None => { let y = vm.w.sheets[s].at(i, c); (y.v, y.f) = (Val::Empty, None) } }
                }
            }
            vm.w.version += 1;
            Val::Empty
        }
        N::autofit => {
            for x in &r.areas {
                if x.full_rows() || r.by == 'r' {
                    vm.w.sheets[s].info.range_mut(x.r0..=x.r1).for_each(|i| i.1.height = None);
                    vm.w.sheets[s].dirty = true;
                    continue;
                }
                let Some(y) = vm.w.sheets[s].clip(x) else { continue };
                for c in y.c0..=y.c1 {
                    let mut w = 0.0f64;
                    for i in y.r0..=y.r1 {
                        if filled(&vm.w.sheets[s], i, c) && !vm.w.sheets[s].merges.iter().any(|m| m.has(i, c)) {
                            let t = text(vm, s, i, c);
                            let st = &vm.w.books[vm.w.sheets[s].book].styles;
                            let f = st.font(vm.w.sheets[s].style(i, c));
                            let size = f.kid("sz").and_then(|k| k.get("val")?.parse::<f64>().ok()).unwrap_or(11.0) / 11.0 * if f.kid("b").is_some() { 1.06 } else { 1.0 };
                            w = w.max(t.lines().map(pixels).fold(0.0, f64::max) * size);
                        }
                    }
                    if w > 0.0 {
                        vm.w.sheets[s].split_cols(c, c, |c| c.width = Some(((w + 5.0).ceil() / 7.0).min(255.0)));
                    }
                }
            }
            true.into()
        }
        N::specialcells => return special(vm, r, a.need(0, "type")?.long()?, a.long(1, "value", 23)?),
        N::filldown | N::fillright | N::fillup | N::fillleft => {
            for x in &r.areas {
                let (from, to) = match n.n { N::filldown => (Area { r1: x.r0, ..*x }, Area { r0: x.r0 + 1, ..*x }), N::fillup => (Area { r0: x.r1, ..*x }, Area { r1: x.r1.saturating_sub(1), ..*x }), N::fillright => (Area { c1: x.c0, ..*x }, Area { c0: x.c0 + 1, ..*x }), _ => (Area { c0: x.c1, ..*x }, Area { c1: x.c1.saturating_sub(1), ..*x }) };
                if to.r0 <= to.r1 && to.c0 <= to.c1 && from != to {
                    paste(vm, &Rng { sheet: s, areas: vec![from], by: 'c' }, &Rng { sheet: s, areas: vec![to], by: 'c' }, -4104, 0, false, false)?;
                }
            }
            true.into()
        }
        N::autofill => {
            let v = a.need(0, "destination")?.clone();
            let to = as_range(vm, &v, s)?.areas[0];
            fill(vm, s, b, to, a.long(1, "type", 0)?)?;
            true.into()
        }
        N::texttocolumns => {
            let on = |i: usize, k: &str| a.get(i, k).map_or(Ok(false), |v| v.truth());
            if a.long(1, "datatype", 1)? != 1 {
                return bad("TextToColumns with fixed widths is not supported");
            }
            let mut seps = vec![];
            for (i, k, c) in [(4, "tab", '\t'), (5, "semicolon", ';'), (6, "comma", ','), (7, "space", ' ')] {
                if on(i, k)? { seps.push(c) }
            }
            if on(8, "other")? { seps.extend(a.need(9, "otherchar")?.text()?.chars().next()) }
            let several = on(3, "consecutivedelimiter")?;
            let to = match a.get(0, "destination").cloned() { Some(v) => as_range(vm, &v, s)?.areas[0], None => b };
            let Some(x) = vm.w.sheets[s].clip(&b) else { return Ok(true.into()) };
            for i in x.r0..=x.r1 {
                let t = text(vm, s, i, x.c0);
                let (mut l, mut quote) = (vec![String::new()], false);
                for c in t.chars() {
                    if c == '"' { quote = !quote; continue }
                    if seps.contains(&c) && !quote { if !(several && l.last().unwrap().is_empty()) { l.push(String::new()) } } else { l.last_mut().unwrap().push(c) }
                }
                for (j, t) in l.into_iter().enumerate() {
                    enter(vm, s, to.r0 + i - x.r0, to.c0 + j as u32, t.into(), How::Value)?;
                }
            }
            true.into()
        }
        N::next | N::previous => {
            let (y, x) = (b.r0 as i64, if n.n == N::next { 1 } else { -1 });
            cells(s, vec![offset(&Area::one(y as u32, b.c0), 0, x)?])?
        }
        N::hasspill | N::spillingtorange | N::spillparent => {
            calc::settle(vm);
            let a = vm.w.sheets[s]
                .cell(b.r0, b.c0)
                .f
                .as_ref()
                .filter(|f| f.spill)
                .and_then(|f| f.array.get())
                .filter(|a| a.size() > 1);
            return match a {
                a if n.n == N::hasspill => Ok(a.is_some().into()),
                Some(a) if n.n == N::spillparent => cells(s, vec![Area::one(a.r0, a.c0)]),
                Some(a) if (a.r0, a.c0) == (b.r0, b.c0) => cells(s, vec![a]),
                _ => bad("No cells were found."),
            };
        }
        N::currentarray => {
            let f = vm.w.sheets[s]
                .cell(b.r0, b.c0)
                .f
                .as_ref()
                .filter(|f| !f.spill)
                .and_then(|f| f.array.get());
            return f.map_or(bad("No cells were found."), |f| cells(s, vec![f]));
        }
        N::listobject => obj(vm.w.sheets[s]
            .tables
            .iter()
            .position(|t| t.area.has(b.r0, b.c0))
            .map_or(Obj::Nothing, |t| Obj::Table(s, t, 't', None)))?,
        N::name => {
            let me = full_name(vm, r).to_lowercase();
            let k = vm.w.sheets[s].book;
            return vm.w.books[k].names.iter().find(|n| n.text.to_lowercase() == me).map_or_else(|| fail(1004), |x| obj(Obj::Name(k, x.name.as_str().into())));
        }
        N::style => "Normal".into(),
        N::comment => obj(Obj::Nothing)?,
        N::hyperlinks => obj(Obj::Quiet("Hyperlinks"))?,
        N::formatconditions => { vm.note("FormatConditions: conditional formats are not added or changed".into()); obj(Obj::Quiet("FormatConditions"))? }
        N::addcomment | N::characters | N::errors | N::outlinelevel | N::displayformat | N::pagebreak | N::phonetic => { vm.note(format!("Range.{} is accepted but not saved", n.s)); obj(Obj::Quiet("Object"))? }
        N::borderaround => {
            let (w, c) = (a.long(1, "weight", 2)?, a.get(3, "color").cloned());
            for i in 7..=10 {
                let o = Obj::Border(r.clone(), i);
                put(vm, &o, &Name::new("linestyle"), Args::default(), Val::Long(a.long(0, "linestyle", 1)?), false)?;
                put(vm, &o, &Name::new("weight"), Args::default(), Val::Long(w), false)?;
                if let Some(c) = &c { put(vm, &o, &Name::new("color"), Args::default(), c.clone(), false)? }
            }
            true.into()
        }
        N::printout | N::exportasfixedformat => return say(1004, "printing and PDF are not supported"),
        _ => { let _ = me; return no(&Obj::Range(r.clone()), n) }
    })
}
fn n_large(n: &u64) -> u64 { *n }
fn n_is(_: u64, x: bool) -> bool { x }
/// Whole rows or columns; those that touch become one block.
fn merge_lines(l: &[Area], rows: bool) -> Vec<Area> {
    let mut o: Vec<Area> = vec![];
    for a in l {
        let x = if rows { Area { c0: 0, c1: COLS - 1, ..*a } } else { Area { r0: 0, r1: ROWS - 1, ..*a } };
        if !o.contains(&x) { o.push(x) }
    }
    o
}
/// About how wide a text is in Calibri 11.
fn pixels(t: &str) -> f64 {
    t.chars().map(|c| match c { 'i' | 'j' | 'l' | 'I' | '.' | ',' | '\'' | ':' | ';' | '|' | '!' | ' ' => 3.6, 'f' | 't' | 'r' | '-' | '(' | ')' => 4.8, 'm' | 'w' | 'M' | 'W' | '@' | '%' => 11.5, c if c.is_ascii_uppercase() => 8.4, _ => 7.2 }).sum()
}
fn swap_text(t: &str, what: &str, with: &str, case: bool) -> String {
    if what.contains(['*', '?']) {
        // From the first place that fits to the last.
        let c: Vec<char> = t.chars().collect();
        let fits = |i: usize, j: usize| calc::wild(&c[i..j].iter().collect::<String>(), what);
        for i in 0..c.len() {
            if let Some(j) = (i..=c.len()).rev().find(|j| fits(i, *j)) {
                return c[..i].iter().chain(with.chars().collect::<Vec<_>>().iter()).chain(&c[j..]).collect();
            }
        }
        return t.into();
    }
    let what = what.replace("~*", "*").replace("~?", "?").replace("~~", "~");
    if case { return t.replace(&what, with) }
    let (c, w): (Vec<char>, Vec<char>) = (t.chars().collect(), what.to_lowercase().chars().collect());
    let (mut o, mut i) = (String::new(), 0);
    while i < c.len() {
        if !w.is_empty() && i + w.len() <= c.len() && c[i..i + w.len()].iter().zip(&w).all(|(a, b)| a.to_lowercase().next() == Some(*b)) {
            o += with;
            i += w.len();
        } else {
            o.push(c[i]);
            i += 1;
        }
    }
    o
}
/// AutoFill: goes on with numbers, dates, months, days and texts that end in a number.
fn fill(vm: &mut Vm, s: usize, from: Area, to: Area, kind: i32) -> Res<()> {
    let down = to.c0 == from.c0 && to.c1 == from.c1;
    if to.meet(&from) != Some(from) || !down && (to.r0, to.r1) != (from.r0, from.r1) || (to.r0, to.c0) != (from.r0, from.c0) {
        return bad("AutoFill method of Range class failed");
    }
    allowed(vm, &Rng { sheet: s, areas: vec![to], by: 'c' })?;
    let (n, end) = if down { (from.rows(), to.rows()) } else { (from.cols(), to.cols()) };
    let at = |line: u32, i: u32| if down { (from.r0 + i, line) } else { (line, from.c0 + i) };
    let names: [Vec<String>; 4] = { let l = |x: &[&str], k: usize| x.iter().map(|s| s[..k.min(s.len())].to_string()).collect::<Vec<_>>(); [l(&crate::format::MONTHS, 20), l(&crate::format::MONTHS, 3), l(&crate::format::DAYS, 20), l(&crate::format::DAYS, 3)] };
    for line in if down { from.c0..=from.c1 } else { from.r0..=from.r1 } {
        let src: Vec<Cell> = (0..n).map(|i| { let (r, c) = at(line, i); calc::cell(vm, s, r, c); vm.w.sheets[s].cell(r, c).clone() }).collect();
        let nums: Vec<f64> = src.iter().filter_map(|x| if let (Val::Double(v), None) = (&x.v, &x.f) { Some(*v) } else { None }).collect();
        let date = vm.w.books[vm.w.sheets[s].book].styles.kind(src[0].style) == 1;
        // The best line through the numbers; a single one stays, a single date counts on.
        let line_of = (nums.len() == n as usize && kind != 1 && (n > 1 || date || kind == 2)).then(|| {
            if n == 1 {
                return (nums[0], 1.0);
            }
            let (m, k) = ((n - 1) as f64 / 2.0, nums.iter().sum::<f64>() / n as f64);
            let slope = nums.iter().enumerate().map(|(i, v)| (i as f64 - m) * (v - k)).sum::<f64>() / (0..n).map(|i| (i as f64 - m).powi(2)).sum::<f64>();
            (k - slope * m, slope)
        });
        for i in n..end {
            let x = src[(i % n) as usize].clone();
            let (r, c) = at(line, i);
            let turn = (i / n * n) as i64;
            let f = x.f.as_ref().map(|f| Formula::new(&if down { moved(&f.text, turn, 0) } else { moved(&f.text, 0, turn) }));
            let v = match (&x.v, line_of) {
                (Val::Double(_), Some((a, b))) if f.is_none() => { let v = a + b * i as f64; Val::Double(crate::format::round_text(v, 10).parse().unwrap_or(v)) }
                (Val::Str(t), _) if f.is_none() && kind != 1 => {
                    let step = i / n;
                    if let Some((l, k)) = names.iter().find_map(|l| l.iter().position(|m| m.eq_ignore_ascii_case(t)).map(|k| (l, k))) {
                        // Two names set the step.
                        let one = if n > 1 { let next = |j: usize| if let Val::Str(t) = &src[j].v { l.iter().position(|m| m.eq_ignore_ascii_case(t)) } else { None }; match (next(0), next(1)) { (Some(a), Some(b)) => (b + l.len() - a) % l.len(), _ => 1 } } else { 1 };
                        let _ = k;
                        let base = if let Val::Str(t) = &src[0].v { l.iter().position(|m| m.eq_ignore_ascii_case(t)).unwrap_or(k) } else { k };
                        l[(base + one * i as usize) % l.len()].as_str().into()
                    } else {
                        let d = t.len() - t.bytes().rev().take_while(|c| c.is_ascii_digit()).count();
                        match t[d..].parse::<u64>() {
                            Ok(v) if d < t.len() => {
                                // Item 1, Item 3 goes on with Item 5
                                let num = |j: usize| if let Val::Str(u) = &src[j].v { u.get(d..).filter(|_| u.get(..d) == Some(&t[..d]))?.parse::<i64>().ok() } else { None };
                                let v = if n > 1 && let (Some(a), Some(b)) = (num(0), num(1)) && (0..n as usize).all(|j| num(j).is_some()) { a + (b - a) * i as i64 } else { v as i64 + step as i64 };
                                format!("{}{:0w$}", &t[..d], v.abs(), w = t.len() - d).into()
                            }
                            _ => x.v.clone(),
                        }
                    }
                }
                (v, _) => v.clone(),
            };
            let y = vm.w.sheets[s].at(r, c);
            if kind != 3 {
                (y.v, y.f) = (v, f);
            }
            if kind != 4 {
                y.style = x.style;
            }
        }
    }
    vm.w.version += 1;
    vm.changed(&Rc::new(Rng { sheet: s, areas: vec![to], by: 'c' }))
}

fn colour(v: &Val) -> Res<u32> {
    let n = v.num()?;
    if n < 0.0 { return fail(1004) }
    Ok(swap(n as u32 & 0xFFFFFF))
}
/// The colours of the standard theme, if the workbook has none.
fn themed(s: &Styles, i: i32) -> Option<u32> {
    const OFFICE: [u32; 12] = [0xFFFFFF, 0x000000, 0xE7E6E6, 0x44546A, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5, 0x70AD47, 0x0563C1, 0x954F72];
    let k = usize::try_from(i - 1).ok()?;
    s.colour(Some(&Node::new("color", &[("theme", &k.to_string())]))).or(OFFICE.get(k).copied())
}
fn tinted(c: u32, t: f64) -> u32 {
    let f = |v: u32| { let v = v as f64; (if t < 0.0 { v * (1.0 + t) } else { v + (255.0 - v) * t }).round().clamp(0.0, 255.0) as u32 };
    f(c >> 16 & 255) << 16 | f(c >> 8 & 255) << 8 | f(c & 255)
}
fn line_style(style: i32, weight: i32) -> &'static str {
    match (style, weight) {
        (NONE, _) => "none",
        (-4119, _) => "double",
        (-4115, -4138) => "mediumDashed",
        (-4115, _) => "dashed",
        (-4118, _) => "dotted",
        (4, -4138) => "mediumDashDot",
        (4, _) => "dashDot",
        (5, -4138) => "mediumDashDotDot",
        (5, _) => "dashDotDot",
        (13, _) => "slantDashDot",
        (_, 1) => "hair",
        (_, -4138) => "medium",
        (_, 4) => "thick",
        _ => "thin",
    }
}

/// Writes a property.
pub fn put(vm: &mut Vm, o: &Obj, n: &Name, a: Args, v: Val, set: bool) -> Res<()> {
    let v = if !set && matches!(v, Val::Obj(_)) { vm.plain(v)? } else { v };
    match o {
        Obj::Nothing => return fail(91),
        Obj::Range(r) => return range_put(vm, r, n, a, v, set),
        Obj::App => match n.n {
            N::enableevents => vm.ui.events = v.truth()?,
            N::cutcopymode => vm.ui.clip = None,
            N::range | N::cells | N::activecell | N::selection => {
                let Val::Obj(x) = app(vm, n, a)? else { return fail(1004) };
                return put(vm, &x, &Name::new("value"), Args::default(), v, false);
            }
            N::screenupdating | N::displayalerts | N::statusbar | N::calculation | N::cursor | N::interactive | N::displaystatusbar | N::displayformulabar | N::visible | N::asktoupdatelinks | N::copyobjectswithcells | N::enableanimations | N::caption | N::windowstate | N::displayscrollbars | N::displayfullscreen | N::maxchange | N::maxiterations | N::iteration | N::usercontrol | N::referencestyle | N::enablecancelkey | N::printcommunication | N::automationsecurity | N::sheetsinnewworkbook | N::username | N::calculatebeforesave | N::alertbeforeoverwriting | N::windows => drop(vm.ui.props.insert(n.s.to_string(), v)),
            _ => return no(o, n),
        },
        Obj::Sheet(s) => {
            let s = *s;
            match n.n {
                N::name => return { let t = v.text()?; rename(vm, s, &t) },
                N::visible => {
                    let h = match v { Val::Bool(b) => !b as u8, v => match v.long()? { 0 => 1, 2 => 2, _ => 0 } };
                    let b = vm.w.sheets[s].book;
                    if h > 0 && !vm.w.books[b].sheets.iter().any(|x| *x != s && vm.w.sheets[*x].hidden == 0) {
                        return bad("Unable to set the Visible property of the Worksheet class");
                    }
                    vm.w.sheets[s].hidden = h;
                    vm.w.books[b].dirty = true;
                    if h > 0 && vm.w.books[b].active == s {
                        let next = vm.w.books[b].sheets.iter().copied().find(|x| vm.w.sheets[*x].hidden == 0).unwrap();
                        vm.w.books[b].active = next;
                    }
                }
                N::autofiltermode => if !v.truth()? { drop_filter(vm, s)? },
                N::range | N::cells => {
                    let Val::Obj(x) = sheet_get(vm, s, n, a)? else { return fail(1004) };
                    return put(vm, &x, &Name::new("value"), Args::default(), v, false);
                }
                N::enablecalculation | N::enableselection | N::displaypagebreaks | N::enableoutlining | N::enableautofilter | N::scrollarea | N::standardwidth | N::transitionexpeval => drop(vm.ui.props.insert(n.s.to_string(), v)),
                _ => return no(o, n),
            }
        }
        Obj::Book(_) => match n.n { N::saved | N::updatelinks | N::savelinkvalues | N::precisionasdisplayed | N::checkcompatibility | N::forcefullcalculation => {} _ => return no(o, n) },
        Obj::Err => match n.n { N::number => vm.err.0 = v.long()?, N::description => vm.err.1 = v.text()?.to_string(), N::source => vm.err.2 = v.text()?.to_string(), _ => {} },
        Obj::Font(r) => {
            let on = |v: &Val| -> Res<bool> { v.truth() };
            match n.n {
                N::bold | N::italic | N::strikethrough => { let k = match n.n { N::bold => "b", N::italic => "i", _ => "strike" }; let y = on(&v)?; restyle(vm, r, |s, x| s.set_font(x, k, y.then_some(&[][..])))? }
                N::underline => {
                    let u = match &v { Val::Bool(b) => if *b { "single" } else { "none" }, v => match v.long()? { -4119 => "double", 4 => "singleAccounting", 5 => "doubleAccounting", NONE => "none", _ => "single" } };
                    let attributes = [("val", u)];
                    let underline = match u { "none" => None, "single" => Some(&[][..]), _ => Some(attributes.as_slice()) };
                    restyle(vm, r, |s, x| s.set_font(x, "u", underline))?
                }
                N::superscript | N::subscript => { let k = if n.n == N::superscript { "superscript" } else { "subscript" }; let y = on(&v)?; let attributes = [("val", k)]; restyle(vm, r, |s, x| s.set_font(x, "vertAlign", y.then_some(attributes.as_slice())))? }
                N::size => { let z = v.num()?; if !(1.0..=409.0).contains(&z) { return bad("Unable to set the Size property of the Font class") } let t = crate::book::general(z); restyle(vm, r, |s, x| s.set_font(x, "sz", Some(&[("val", &t)])))? }
                N::name => { let t = escape(&v.text()?); restyle(vm, r, |s, x| s.set_font(x, "name", Some(&[("val", &t)])))? }
                N::fontstyle => { let t = v.text()?.to_lowercase(); let (b, i) = (t.contains("bold"), t.contains("italic")); restyle(vm, r, |s, x| { let x = s.set_font(x, "b", b.then_some(&[][..])); s.set_font(x, "i", i.then_some(&[][..])) })? }
                N::color => { let c = format!("FF{:06X}", colour(&v)?); restyle(vm, r, |s, x| s.set_font(x, "color", Some(&[("rgb", &c)])))? }
                N::colorindex => { let i = v.long()?; let c = if i < 1 { None } else { Some(palette(i).ok_or_else(|| fault(1004))?) }.map(|c| format!("FF{c:06X}")); restyle(vm, r, |s, x| s.set_font(x, "color", c.as_ref().map(|c| [("rgb", &c[..])]).as_ref().map(|c| &c[..])))? }
                N::themecolor => { let i = v.long()? - 1; let t = i.to_string(); if !(0..12).contains(&i) { return fail(1004) } restyle(vm, r, |s, x| if themed(s, i + 1) == s.colour(Some(&Node::new("color", &[("theme", &t)]))) { s.set_font(x, "color", Some(&[("theme", &t)])) } else { let c = format!("FF{:06X}", themed(s, i + 1).unwrap_or(0)); s.set_font(x, "color", Some(&[("rgb", &c)])) })? }
                N::tintandshade => { let t = v.num()?; if t != 0.0 { restyle(vm, r, |s, x| { let c = format!("FF{:06X}", tinted(s.colour(s.font(x).kid("color")).unwrap_or(0), t)); s.set_font(x, "color", Some(&[("rgb", &c)])) })? } }
                N::outlinefont | N::shadow | N::themefont => {}
                _ => return no(o, n),
            }
        }
        Obj::Fill(r) => match n.n {
            N::color => { let c = colour(&v)?; restyle(vm, r, |s, x| s.set_fill(x, Some(c)))? }
            N::colorindex => { let i = v.long()?; let c = if i < 1 { None } else { Some(palette(i).ok_or_else(|| fault(1004))?) }; restyle(vm, r, |s, x| s.set_fill(x, c))? }
            N::pattern => { let none = matches!(v.long()?, NONE | -4105); restyle(vm, r, |s, x| if none { s.set_fill(x, None) } else if s.fill(x).is_none() { s.set_fill(x, Some(0xFFFFFF)) } else { x })? }
            N::themecolor => { let i = v.long()?; restyle(vm, r, |s, x| { let c = themed(s, i); s.set_fill(x, c) })? }
            N::tintandshade => { let t = v.num()?; if t != 0.0 { restyle(vm, r, |s, x| match s.fill(x) { Some(c) => s.set_fill(x, Some(tinted(c, t))), None => x })? } }
            N::patterncolorindex | N::patterncolor | N::patterntintandshade | N::patternthemecolor => {}
            _ => return no(o, n),
        },
        Obj::Borders(r) => {
            for i in [7, 8, 9, 10, 11, 12] {
                put(vm, &Obj::Border(r.clone(), i), n, Args::default(), v.clone(), set)?;
            }
        }
        Obj::Border(r, i) => {
            let i = *i;
            side(i)?;
            // Which cells have a line at this edge, and on which side.
            let mut l: Vec<(Area, &'static str)> = vec![];
            for b in &r.areas {
                match i {
                    7 => l.push((Area { c1: b.c0, ..*b }, "left")),
                    8 => l.push((Area { r1: b.r0, ..*b }, "top")),
                    9 => l.push((Area { r0: b.r1, ..*b }, "bottom")),
                    10 => l.push((Area { c0: b.c1, ..*b }, "right")),
                    11 if b.cols() > 1 => { l.push((Area { c1: b.c1 - 1, ..*b }, "right")); l.push((Area { c0: b.c0 + 1, ..*b }, "left")) }
                    12 if b.rows() > 1 => { l.push((Area { r1: b.r1 - 1, ..*b }, "bottom")); l.push((Area { r0: b.r0 + 1, ..*b }, "top")) }
                    11 | 12 => {}
                    i => l.push((*b, side(i)?)),
                }
            }
            for (x, k) in l {
                let one = Rng { sheet: r.sheet, areas: vec![x], by: 'c' };
                let now = |s: &Styles, x: u32| s.border(x).kid(k).and_then(|b| b.get("style")).unwrap_or("none").to_string();
                match n.n {
                    N::linestyle => {
                        let t = match &v { Val::Bool(b) => if *b { 1 } else { NONE }, v => v.long()? };
                        restyle(vm, &one, |s, x| s.set_border(x, k, Some(line_style(t, 2)), None))?;
                        if t == NONE {
                            // The neighbour may have the same line on its side.
                            let (dr, dc, back) = match k { "left" => (0, -1, "right"), "right" => (0, 1, "left"), "top" => (-1, 0, "bottom"), _ => (1, 0, "top") };
                            if let Ok(y) = offset(&x, dr, dc) && k != "diagonal" && !y.full_cols() && !y.full_rows() && vm.w.sheets[r.sheet].clip(&y) == Some(y) {
                                restyle(vm, &Rng { sheet: r.sheet, areas: vec![y], by: 'c' }, |s, x| if s.border(x).kid(back).is_some_and(|b| b.get("style").is_some()) { s.set_border(x, back, Some("none"), None) } else { x })?;
                            }
                        }
                    }
                    N::weight => { let w = v.long()?; restyle(vm, &one, |s, x| { let t = match &now(s, x)[..] { "dashed" | "mediumDashed" => -4115, "dotted" => -4118, "dashDot" | "mediumDashDot" => 4, "dashDotDot" | "mediumDashDotDot" => 5, _ => 1 }; s.set_border(x, k, Some(line_style(t, w)), None) })? }
                    N::color => { let c = colour(&v)?; restyle(vm, &one, |s, x| s.set_border(x, k, None, Some(c)))? }
                    N::colorindex => { let i = v.long()?; if i > 0 { let c = palette(i).ok_or_else(|| fault(1004))?; restyle(vm, &one, |s, x| s.set_border(x, k, None, Some(c)))? } }
                    N::themecolor => { let i = v.long()?; restyle(vm, &one, |s, x| { let c = themed(s, i); s.set_border(x, k, None, c) })? }
                    N::tintandshade => {}
                    _ => return no(o, n),
                }
            }
        }
        Obj::Valid(_) => match n.n { N::ignoreblank | N::incelldropdown | N::inputtitle | N::errortitle | N::inputmessage | N::errormessage | N::showinput | N::showerror => {} _ => return no(o, n) },
        Obj::Name(b, k) => match n.n {
            N::refersto | N::value => { let t = v.text()?; vm.w.set_name(*b, k, t.strip_prefix('=').unwrap_or(&t).into()) }
            N::name => { let t = v.text()?; if let Some(x) = vm.w.books[*b].names.iter_mut().find(|n| n.name.eq_ignore_ascii_case(k)) { x.name = t.to_string() } vm.w.books[*b].dirty = true }
            N::visible | N::comment => {}
            _ => return no(o, n),
        },
        Obj::Table(s, t, k, i) => match (k, i, n.n) {
            ('t', _, N::name | N::displayname) => { let new = v.text()?.to_string(); vm.w.rename_table(*s, *t, &new) }
            ('t', _, N::tablestyle | N::showautofilter | N::showtablestylerowstripes | N::showautofilterdropdown | N::comment) => {}
            ('t', _, N::showtotals) if !v.truth()? && !vm.w.sheets[*s].tables[*t].total => {}
            ('c', Some(i), N::name) => {
                let a = vm.w.sheets[*s].tables[*t].area;
                let text = v.text()?;
                put_cell(vm, *s, a.r0, a.c0 + i, Val::Str(text.clone()), None);
                let x = &mut vm.w.sheets[*s].tables[*t];
                (x.cols[*i as usize], x.dirty) = (text.to_string(), true);
            }
            _ => return no(o, n),
        },
        Obj::Sort(s) => {
            let x = vm.ui.sorts.entry(*s).or_default();
            match n.n { N::header => x.header = v.long()?, N::matchcase => x.case = v.truth()?, N::orientation => x.right = v.long()? == 2, N::sortmethod => {} _ => return no(o, n) }
        }
        Obj::Quiet(k) => if *k == "Window" { vm.note("window settings, such as FreezePanes, are not saved".into()) },
        Obj::Inst(i) => {
            let prog = vm.prog.clone();
            let u = &prog.units[i.unit];
            if let Some(l) = u.procs.get(&*n.s) {
                let want = if set { Kind::Set } else { Kind::Let };
                let k = l.iter().copied().find(|k| prog.procs[*k].sort == want).ok_or_else(|| fault(451))?;
                let mut l = a.v;
                l.push(v);
                return vm.call_vals(k, l, Some(i.clone())).map(drop);
            }
            let k = u.fields.iter().position(|d| d.name.eq_ignore_ascii_case(&n.s)).ok_or_else(|| fault(438))?;
            *i.fields[k].borrow_mut() = v.to(&u.fields[k].ty)?;
        }
        Obj::Coll(c) if n.n == N::item && c.borrow().kind == "ArrayList" => { let i = a.need(0, "index")?.long()? as usize; c.borrow_mut().items.get_mut(i).ok_or_else(|| fault(9))?.1 = v }
        Obj::Dict(d) => {
            let k = |vm: &mut Vm| -> Res<Val> { match a.need(0, "key")?.clone() { v @ Val::Obj(Obj::Range(_)) => vm.plain(v), v => Ok(v) } };
            match n.n {
                N::item => { let k = k(vm)?; d.borrow_mut().set(k, v)? }
                N::comparemode => { if !d.borrow().is_empty() { return fail(5) } d.borrow_mut().fold = v.long()? == 1 }
                N::key => { let k = k(vm)?; let at = d.borrow().at(&k)?.ok_or_else(|| fault(32811))?; let x = d.borrow().items[at].as_ref().unwrap().1.clone(); d.borrow_mut().remove(&k)?; d.borrow_mut().set(v, x)? }
                _ => return no(o, n),
            }
        }
        Obj::Regex(r) => { let mut r = r.borrow_mut(); match n.n { N::pattern => r.pattern = v.text()?.to_string(), N::global => r.global = v.truth()?, N::ignorecase => r.fold = v.truth()?, N::multiline => r.lines = v.truth()?, _ => return fail(438) } }
        _ => return no(o, n),
    }
    Ok(())
}
fn range_put(vm: &mut Vm, r: &Rc<Rng>, n: &Name, a: Args, v: Val, _set: bool) -> Res<()> {
    let s = r.sheet;
    if vm.w.sheets[s].gone {
        return say(-2147221080, "Automation error: the sheet was deleted");
    }
    let align = |vm: &mut Vm, k: &'static str, v: Option<String>| restyle(vm, r, |s, x| s.set_align(x, k, v.as_deref()));
    match n.n {
        N::value | N::formula | N::formulalocal => write(vm, r, v, How::Value),
        N::formula2 => write(vm, r, v, How::Flow),
        N::formula2r1c1 => write(vm, r, v, How::FlowR1c1),
        N::value2 => write(vm, r, v, How::Plain),
        N::formular1c1 | N::formular1c1local => write(vm, r, v, How::R1c1),
        N::formulaarray => {
            let t = v.text()?;
            let Some(t) = t.strip_prefix('=') else { return write(vm, r, v, How::Value) };
            let b = r.areas[0];
            // Either way of writing references is allowed.
            let t = if calc::parse(t, &vm.w, vm.w.sheets[s].book, s).is_some() && !t.contains("C[") && !t.contains("R[") { t.to_string() } else { from_r1c1(t, b.r0, b.c0)? };
            write(vm, r, Val::Empty, How::Value)?;
            vm.w.set_array(s, b, &t);
            vm.changed(r)
        }
        N::cells | N::item | N::range | N::offset | N::resize | N::rows | N::columns => {
            let Val::Obj(x) = range_get(vm, r, n, a)? else { return fail(1004) };
            put(vm, &x, &Name::new("value"), Args::default(), v, false)
        }
        N::numberformat | N::numberformatlocal => {
            let t = v.text()?;
            let t = if t.eq_ignore_ascii_case("general") { "General".into() } else { t };
            restyle(vm, r, |s, x| s.set_code(x, &t))
        }
        N::horizontalalignment => { let t = match v.long()? { -4108 => "center", -4131 => "left", -4152 => "right", -4130 => "justify", -4117 => "distributed", 5 => "fill", 7 => "centerContinuous", 1 => "", _ => return fail(1004) }; align(vm, "horizontal", (!t.is_empty()).then(|| t.into())) }
        N::verticalalignment => { let t = match v.long()? { -4108 => "center", -4160 => "top", -4107 => "", -4130 => "justify", -4117 => "distributed", _ => return fail(1004) }; align(vm, "vertical", (!t.is_empty()).then(|| t.into())) }
        N::wraptext => { let y = v.truth()?; align(vm, "wrapText", y.then(|| "1".into())) }
        N::shrinktofit => { let y = v.truth()?; align(vm, "shrinkToFit", y.then(|| "1".into())) }
        N::indentlevel => { let y = v.long()?; align(vm, "indent", (y > 0).then(|| y.to_string())) }
        N::orientation => { let y = match v.long()? { -4128 => 0, -4171 => 90, -4170 => 180, -4166 => 255, n if n < 0 => 90 - n, n => n }; align(vm, "textRotation", (y != 0).then(|| y.to_string())) }
        N::readingorder | N::addindent | N::formulahidden | N::outlinelevel | N::id | N::pagebreak => Ok(()),
        N::locked => { let y = v.truth()?; restyle(vm, r, |s, x| s.set_locked(x, y)) }
        N::mergecells => range_get(vm, r, &Name::new(if v.truth()? { "merge" } else { "unmerge" }), Args::default()).map(drop),
        N::hidden => {
            let y = v.truth()?;
            for b in &r.areas {
                if b.full_cols() { vm.w.sheets[s].split_cols(b.c0, b.c1, |c| c.hidden = y) } else if b.full_rows() { rows(vm, s, b, |i| i.hidden = y) } else { return bad("Unable to set the Hidden property of the Range class") }
            }
            Ok(())
        }
        N::columnwidth => {
            let w = v.num()?;
            if !(0.0..=255.0).contains(&w) {
                return bad("Unable to set the ColumnWidth property of the Range class");
            }
            let px = if w < 1.0 { (w * 12.0).round() } else { (w * 7.0).round() + 5.0 };
            for b in &r.areas {
                vm.w.sheets[s].split_cols(b.c0, b.c1, |c| if w == 0.0 { c.hidden = true } else { (c.width, c.hidden) = (Some(px / 7.0), false) });
            }
            Ok(())
        }
        N::rowheight => {
            let h = v.num()?;
            if !(0.0..=409.5).contains(&h) {
                return bad("Unable to set the RowHeight property of the Range class");
            }
            for b in &r.areas {
                rows(vm, s, b, |i| if h == 0.0 { i.hidden = true } else { (i.height, i.hidden) = (Some((h * 4.0).round() / 4.0), false) });
            }
            Ok(())
        }
        N::name => { let t = v.text()?; let to = full_name(vm, r); set_name(vm, vm.w.sheets[s].book, &t, to) }
        N::style => {
            // The few cell styles that are only a number format.
            let t = v.text()?;
            let code = match &*t { "Percent" => "0%", "Comma" => "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)", "Comma [0]" => "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)", "Currency" => "_($* #,##0.00_);_($* \\(#,##0.00\\);_($* \"-\"??_);_(@_)", "Normal" => { restyle(vm, r, |_, _| 0)?; return Ok(()) } _ => { vm.note(format!("the cell style {t} is not applied")); return Ok(()) } };
            restyle(vm, r, |s, x| s.set_code(x, code))
        }
        _ => no(&Obj::Range(r.clone()), n),
    }
}
/// Changes rows; those far below the data only up to a limit.
fn rows(vm: &mut Vm, s: usize, b: &Area, f: impl Fn(&mut crate::book::Row)) {
    let sheet = &mut vm.w.sheets[s];
    sheet.dirty = true;
    let last = b.r1.min((sheet.rows.len() as u32 + 10_000).max(b.r0 + 100_000));
    (b.r0..=last).for_each(|r| f(sheet.info.entry(r).or_default()));
}
/// Whether a format shows a date.
pub fn dated(code: &str) -> bool {
    is_date(code)
}
