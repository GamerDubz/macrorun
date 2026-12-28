//! What a macro changed: the workbook as it was, compared with what became of it.

use crate::book::{Area, COLS, Cell, ROWS, Row, Sheet, World, col_name};
use crate::json::Json;
use crate::style::Styles;
use crate::value::Val;
use std::collections::BTreeSet;

/// The workbook as it was. Rows and columns that go in or out do so here too, so that a cell that only moved is not a change.
pub struct Before {
    pub world: World,
    book: usize,
    /// Name, and whether it is hidden.
    sheets: Vec<(String, u8)>,
    order: Vec<usize>,
    active: usize,
    moves: Vec<(usize, Json)>,
}

fn map(l: Vec<(&str, Json)>) -> Json {
    Json::Map(l.into_iter().map(|(k, v)| (k.into(), v)).collect())
}
fn str(s: impl Into<String>) -> Json {
    Json::Str(s.into())
}
fn num(n: usize) -> Json {
    Json::Num(n as f64)
}
fn list<T: Into<String>>(l: impl IntoIterator<Item = T>) -> Json {
    Json::List(l.into_iter().map(str).collect())
}

/// A value as the file will have it.
fn value(v: &Val) -> Json {
    match v {
        Val::Empty => Json::Null,
        Val::Str(s) => str(&**s),
        Val::Bool(b) => Json::Bool(*b),
        Val::Err(n) => str(crate::calc::err_text(*n)),
        v => Json::Num(v.num().unwrap_or(0.0)),
    }
}
fn same(a: &Val, b: &Val) -> bool {
    match (value(a), value(b)) {
        // The last digits of a sum depend on its order.
        (Json::Num(a), Json::Num(b)) => (a - b).abs() <= 1e-14 * a.abs().max(b.abs()),
        (x, y) => x == y && matches!(a, Val::Err(_)) == matches!(b, Val::Err(_)),
    }
}
fn formula(x: &Cell, r: u32, c: u32) -> Option<String> {
    crate::calc::own(x, r, c).map(|f| {
        if !f.spill && f.array.get().is_some() {
            format!("{{={}}}", f.text)
        } else {
            format!("={}", f.text)
        }
    })
}
fn blank(c: &Cell) -> bool {
    matches!(c.v, Val::Empty) && c.f.is_none()
}

/// Few blocks that hold exactly the cells, which come row by row.
fn blocks(cells: impl IntoIterator<Item = (u32, u32)>) -> Vec<Area> {
    let mut runs: Vec<Area> = vec![];
    for (r, c) in cells {
        match runs.last_mut() {
            Some(l) if l.r0 == r && l.c1 + 1 == c => l.c1 = c,
            _ => runs.push(Area::one(r, c)),
        }
    }
    let mut open = std::collections::HashMap::<(u32, u32), usize>::new();
    let mut out: Vec<Area> = vec![];
    for a in runs {
        match open.get(&(a.c0, a.c1)) {
            Some(i) if out[*i].r1 + 1 == a.r0 => out[*i].r1 = a.r0,
            _ => {
                open.insert((a.c0, a.c1), out.len());
                out.push(a);
            }
        }
    }
    out
}
fn names(l: &[Area]) -> Json {
    list(l.iter().map(Area::name))
}
fn rows(a: u32, b: u32) -> String {
    format!("{}:{}", a + 1, b + 1)
}
fn cols(a: u32, b: u32) -> String {
    format!("{}:{}", col_name(a), col_name(b))
}

/// What differs between two styles, as they are now.
fn looks(s: &Styles, a: u32, b: u32) -> Vec<(String, Json)> {
    let mut o = vec![];
    let mut add = |k: &str, x: Json, y: Json| {
        if x != y {
            o.push((k.to_string(), Json::List(vec![x, y])));
        }
    };
    add("number_format", str(&**s.code(a)), str(&**s.code(b)));
    let color = |c: Option<u32>| c.map_or(Json::Null, |c| str(format!("#{c:06X}")));
    add("fill", color(s.fill(a)), color(s.fill(b)));
    let font = |xf: u32, k: &str| match s.font(xf).kid(k) {
        n if matches!(k, "b" | "i" | "strike") => Json::Bool(n.is_some_and(|n| !matches!(n.get("val"), Some("0" | "false")))),
        None => Json::Null,
        Some(n) if k == "color" => color(s.colour(Some(n))),
        Some(n) => str(n.get("val").unwrap_or("single")),
    };
    for (k, name) in [("b", "bold"), ("i", "italic"), ("u", "underline"), ("strike", "strikethrough"), ("name", "font"), ("sz", "size"), ("color", "font_color")] {
        add(name, font(a, k), font(b, k));
    }
    for side in ["left", "right", "top", "bottom", "diagonal"] {
        let line = |xf: u32| s.border(xf).kid(side).and_then(|k| k.get("style").map(|v| (v.to_string(), s.colour(k.kid("color")))));
        let show = |l: Option<(String, Option<u32>)>| l.map_or(Json::Null, |(v, c)| str(c.map_or(v.clone(), |c| format!("{v} #{c:06X}"))));
        add(&format!("border_{side}"), show(line(a)), show(line(b)));
    }
    for (k, name) in [("horizontal", "horizontal"), ("vertical", "vertical"), ("wrapText", "wrap"), ("indent", "indent"), ("textRotation", "rotation"), ("shrinkToFit", "shrink")] {
        let get = |xf| s.align(xf, k).filter(|v| *v != "0" && *v != "general").map_or(Json::Null, str);
        add(name, get(a), get(b));
    }
    add("locked", Json::Bool(s.locked(a)), Json::Bool(s.locked(b)));
    o
}

impl Before {
    pub fn new(w: &World, book: usize) -> Before {
        let b = &w.books[book];
        Before {
            sheets: w.sheets.iter().map(|s| (s.name.clone(), s.hidden)).collect(),
            order: b.sheets.clone(),
            active: b.active,
            moves: vec![],
            book,
            world: World { books: w.books.iter().map(|b| b.outline()).collect(), sheets: w.sheets.clone(), version: 1, before: None },
        }
    }
    /// Does the same here as in the workbook, and remembers what that takes away.
    pub fn insert(&mut self, s: usize, a: Area, down: bool, delete: bool) {
        if s >= self.world.sheets.len() {
            return;
        }
        let whole = if down { a.full_rows() } else { a.full_cols() };
        let range = if !whole { a.name() } else if down { rows(a.r0, a.r1) } else { cols(a.c0, a.c1) };
        let what = match (whole, down, delete) {
            (true, _, false) => "insert",
            (true, _, true) => "delete",
            (false, true, false) => "insert, moving cells down",
            (false, false, false) => "insert, moving cells right",
            (false, true, true) => "delete, moving cells up",
            (false, false, true) => "delete, moving cells left",
        };
        let mut o = vec![("action", str(what)), ("range", str(range))];
        if delete {
            let sheet = &self.world.sheets[s];
            let lost: Vec<Json> = sheet.clip(&a).map_or(vec![], |a| {
                let all = (a.r0..=a.r1).flat_map(|r| (a.c0..=a.c1).map(move |c| (r, c)));
                all.filter(|x| !blank(sheet.cell(x.0, x.1)))
                    .map(|(r, c)| {
                        let x = sheet.cell(r, c);
                        let mut o =
                            vec![("cell", str(Area::one(r, c).name())), ("was", value(&x.v))];
                        o.extend(formula(x, r, c).map(|f| ("formula_was", str(f))));
                        map(o)
                    })
                    .collect()
            });
            o.push(("lost", Json::List(lost)));
        }
        self.moves.push((s, map(o)));
        let _ = self.world.insert(s, a, down, delete);
    }

    /// The report. Of each sheet it lists all blocks that changed, and up to `details` single cells.
    pub fn report(&self, now: &World, details: usize) -> Json {
        let (was, book) = (&self.world.books[self.book], &now.books[self.book]);
        let old = |s: usize| s < self.sheets.len();
        let name = |s: usize| str(&now.sheets[s].name);
        let mut o = vec![];
        let added: Vec<Json> = book.sheets.iter().filter(|s| !old(**s)).map(|s| name(*s)).collect();
        let deleted: Vec<Json> = self.order.iter().filter(|s| !book.sheets.contains(s)).map(|s| str(&self.sheets[*s].0)).collect();
        let renamed: Vec<Json> = book.sheets.iter().filter(|s| old(**s) && self.sheets[**s].0 != now.sheets[**s].name).map(|s| map(vec![("was", str(&self.sheets[*s].0)), ("now", name(*s))])).collect();
        for (k, l) in [("sheets_added", added), ("sheets_deleted", deleted), ("sheets_renamed", renamed)] {
            if !l.is_empty() {
                o.push((k, Json::List(l)));
            }
        }
        let stay = |l: &[usize], other: &[usize]| l.iter().filter(|s| other.contains(s)).copied().collect::<Vec<_>>();
        if stay(&self.order, &book.sheets) != stay(&book.sheets, &self.order) {
            o.push(("sheet_order", Json::List(book.sheets.iter().map(|s| name(*s)).collect())));
        }
        if self.active != book.active {
            o.push(("active_sheet", name(book.active)));
        }
        let none = Sheet::default();
        let (mut sheets, mut cells, mut formulas, mut again, mut formats) = (vec![], 0, 0, 0, 0);
        for &s in &book.sheets {
            let mut d = Diff { a: self.world.sheets.get(s).unwrap_or(&none), b: &now.sheets[s], styles: &book.styles, details, o: vec![], cells: 0, formulas: 0, again: 0, formats: 0 };
            let moves: Vec<Json> = self.moves.iter().filter(|m| m.0 == s).map(|m| m.1.clone()).collect();
            if !moves.is_empty() {
                d.o.push(("moved", Json::List(moves)));
            }
            let hidden = self.sheets.get(s).map_or(0, |x| x.1);
            if hidden != now.sheets[s].hidden {
                d.o.push(("visibility", str(["visible", "hidden", "very hidden"][now.sheets[s].hidden as usize % 3])));
            }
            d.run();
            cells += d.cells;
            formulas += d.formulas;
            again += d.again;
            formats += d.formats;
            if !d.o.is_empty() {
                let mut one = vec![("sheet", name(s))];
                one.append(&mut d.o);
                sheets.push(map(one));
            }
        }
        let mut defined = vec![];
        let scope = |s: Option<usize>, n: &str| s.map_or(n.to_string(), |s| format!("{}!{n}", now.sheets[s].name));
        let gone = |s: Option<usize>| s.is_some_and(|s| now.sheets[s].gone);
        for n in book.names.iter().filter(|n| !gone(n.sheet)) {
            let had = was.names.iter().find(|x| x.sheet == n.sheet && x.name.eq_ignore_ascii_case(&n.name));
            if had.is_none_or(|h| h.text != n.text) {
                defined.push(map(vec![("name", str(scope(n.sheet, &n.name))), ("was", had.map_or(Json::Null, |h| str(format!("={}", h.text)))), ("now", str(format!("={}", n.text)))]));
            }
        }
        for n in was.names.iter().filter(|n| gone(n.sheet) || !book.names.iter().any(|x| x.sheet == n.sheet && x.name.eq_ignore_ascii_case(&n.name))) {
            defined.push(map(vec![("name", str(scope(n.sheet, &n.name))), ("was", str(format!("={}", n.text))), ("now", Json::Null)]));
        }
        if !defined.is_empty() {
            o.push(("names", Json::List(defined)));
        }
        let any = !(o.is_empty() && sheets.is_empty());
        let mut all = vec![("any", Json::Bool(any)), ("cells", num(cells)), ("formulas", num(formulas)), ("recalculated", num(again)), ("formatted", num(formats))];
        all.append(&mut o);
        all.push(("sheets", Json::List(sheets)));
        map(all)
    }
}

/// One sheet.
struct Diff<'a> {
    a: &'a Sheet,
    b: &'a Sheet,
    styles: &'a Styles,
    details: usize,
    o: Vec<(&'static str, Json)>,
    cells: usize,
    formulas: usize,
    again: usize,
    formats: usize,
}
/// The styles before and after.
type StylePair = (u32, u32);
impl Diff<'_> {
    fn run(&mut self) {
        let (a, b) = (self.a, self.b);
        let (mut changed, mut formulas, mut again) = (vec![], vec![], vec![]);
        let (mut single, mut worked) = (vec![], vec![]);
        let mut looked: Vec<(StylePair, Vec<(u32, u32)>)> = vec![];
        for r in 0..a.rows.len().max(b.rows.len()) as u32 {
            let len = |s: &Sheet| s.rows.get(r as usize).map_or(0, |x| x.len());
            for c in 0..len(a).max(len(b)) as u32 {
                let (x, y) = (a.cell(r, c), b.cell(r, c));
                let (s, t) = (a.style(r, c), b.style(r, c));
                if s != t {
                    match looked.iter_mut().find(|l| l.0 == (s, t)) {
                        Some(l) => l.1.push((r, c)),
                        None => looked.push(((s, t), vec![(r, c)])),
                    }
                }
                if blank(x) && blank(y) {
                    continue;
                }
                let (f, g) = (formula(x, r, c), formula(y, r, c));
                let (moved, equal) = (f != g, same(&x.v, &y.v));
                if !moved && equal {
                    continue;
                }
                let cell = ("cell", str(Area::one(r, c).name()));
                // The formula is the same, only other cells are not.
                if !moved && g.is_some() {
                    again.push((r, c));
                    if worked.len() < self.details {
                        worked.push(map(vec![cell, ("formula", str(g.unwrap_or_default())), ("was", value(&x.v)), ("now", value(&y.v))]));
                    }
                    continue;
                }
                changed.push((r, c));
                if moved {
                    formulas.push((r, c));
                }
                if single.len() < self.details {
                    let mut o = vec![cell, ("was", value(&x.v)), ("now", value(&y.v))];
                    if moved {
                        o.push(("formula_was", f.map_or(Json::Null, str)));
                        o.push(("formula", g.map_or(Json::Null, str)));
                    }
                    single.push(map(o));
                }
            }
        }
        (self.cells, self.formulas, self.again) = (changed.len(), formulas.len(), again.len());
        for (k, l) in [("changed", changed), ("formulas", formulas), ("recalculated", again)] {
            if !l.is_empty() {
                self.o.push((k, names(&blocks(l))));
            }
        }
        let more = self.cells + self.again - single.len() - worked.len();
        for (k, l) in [("cells", single), ("results", worked)] {
            if !l.is_empty() {
                self.o.push((k, Json::List(l)));
            }
        }
        if more > 0 {
            self.o.push(("not_listed", num(more)));
        }
        let mut formats = vec![];
        for ((s, t), l) in looked {
            let mut d = looks(self.styles, s, t);
            if d.is_empty() {
                continue;
            }
            self.formats += l.len();
            d.insert(0, ("ranges".into(), names(&blocks(l))));
            formats.push(Json::Map(d));
        }
        self.columns(&mut formats);
        self.rows(&mut formats);
        if !formats.is_empty() {
            self.o.push(("formats", Json::List(formats)));
        }
        let gone = |x: &[Area], y: &[Area]| x.iter().filter(|m| !y.contains(m)).map(Area::name).collect::<Vec<_>>();
        for (k, l) in [("merged", gone(&b.merges, &a.merges)), ("unmerged", gone(&a.merges, &b.merges))] {
            if !l.is_empty() {
                self.o.push((k, list(l)));
            }
        }
        let table = |t: &crate::book::Table| format!("{} {}", t.name, t.area.name());
        let (old, new): (Vec<_>, Vec<_>) = (a.tables.iter().map(table).collect(), b.tables.iter().map(table).collect());
        if old != new {
            self.o.push(("tables", map(vec![("was", list(old)), ("now", list(new))])));
        }
        // Filters, validation, conditional formats, page setup: only which of them.
        let plain = |n: &str| !matches!(n, "dimension" | "sheetViews" | "sheetFormatPr" | "cols" | "sheetData" | "mergeCells" | "tableParts" | "sheetPr" | "pageMargins" | "extLst");
        let kinds: BTreeSet<&str> = a.parts.iter().chain(&b.parts).map(|p| &*p.0).filter(|n| plain(n)).collect();
        let of = |s: &Sheet, n: &str| s.parts.iter().filter(|p| p.0 == n).map(|p| p.1.clone()).collect::<Vec<_>>();
        let other: Vec<&str> = kinds.into_iter().filter(|n| of(a, n) != of(b, n)).collect();
        if !other.is_empty() {
            self.o.push(("settings", list(other)));
        }
    }

    fn columns(&self, out: &mut Vec<Json>) {
        let look = |s: &Sheet, c: u32| s.col(c).map_or((None, false, 0), |c| (c.width, c.hidden, c.style));
        // Nothing changes between two of these.
        let mut edges: BTreeSet<u32> = self.a.cols.iter().chain(&self.b.cols).flat_map(|c| [c.from, c.to + 1]).collect();
        edges.insert(0);
        let edges: Vec<u32> = edges.into_iter().filter(|c| *c < COLS).collect();
        let mut last = None;
        for (i, &c) in edges.iter().enumerate() {
            let (x, y) = (look(self.a, c), look(self.b, c));
            let end = edges.get(i + 1).map_or(COLS, |c| *c) - 1;
            self.band(out, &mut last, (c, end), x, y, "width", cols);
        }
    }
    fn rows(&self, out: &mut Vec<Json>) {
        let look = |s: &Sheet, r: u32| s.info.get(&r).map_or((None, false, 0), |i: &Row| (i.height, i.hidden, i.style.unwrap_or(0)));
        let mut last = None;
        for r in self.a.info.keys().chain(self.b.info.keys()).copied().collect::<BTreeSet<_>>().into_iter().filter(|r| *r < ROWS) {
            self.band(out, &mut last, (r, r), look(self.a, r), look(self.b, r), "height", rows);
        }
    }
    /// Whole rows or columns. The same change next to the last one makes that longer.
    #[expect(clippy::too_many_arguments, clippy::type_complexity)]
    fn band(&self, out: &mut Vec<Json>, last: &mut Option<(u32, u32, Vec<(String, Json)>)>, at: (u32, u32), x: (Option<f64>, bool, u32), y: (Option<f64>, bool, u32), size: &str, name: fn(u32, u32) -> String) {
        let mut d = if x.2 == y.2 { vec![] } else { looks(self.styles, x.2, y.2) };
        let size_of = |v: Option<f64>| v.map_or(Json::Null, Json::Num);
        if x.0 != y.0 {
            d.push((size.into(), Json::List(vec![size_of(x.0), size_of(y.0)])));
        }
        if x.1 != y.1 {
            d.push(("hidden".into(), Json::List(vec![Json::Bool(x.1), Json::Bool(y.1)])));
        }
        if d.is_empty() {
            return;
        }
        let from = match last {
            Some((from, to, same)) if *to + 1 == at.0 && *same == d => {
                out.pop();
                *from
            }
            _ => at.0,
        };
        *last = Some((from, at.1, d.clone()));
        d.insert(0, ("ranges".into(), list([name(from, at.1)])));
        out.push(Json::Map(d));
    }
}

/// The report for people.
pub fn text(j: &Json) -> String {
    use std::fmt::Write;
    let n = |k: &str| j.get(k).num().unwrap_or(0.0);
    let mut o = String::new();
    if j.get("any") != &Json::Bool(true) {
        o += "The macro changes nothing in the workbook.\n";
    } else {
        let _ = writeln!(o, "Cells changed: {} ({} with another formula). Recalculated: {}. Formatted: {}.", n("cells"), n("formulas"), n("recalculated"), n("formatted"));
    }
    let words = |l: &Json| l.list().iter().map(|x| x.str().unwrap_or("").to_string()).collect::<Vec<_>>().join(", ");
    let show = |v: &Json| if *v == Json::Null { "(empty)".to_string() } else { v.to_string() };
    for (k, t) in [("sheets_added", "New sheets"), ("sheets_deleted", "Deleted sheets"), ("sheet_order", "Sheets are now in this order")] {
        if !j.get(k).list().is_empty() {
            let _ = writeln!(o, "{t}: {}", words(j.get(k)));
        }
    }
    for x in j.get("sheets_renamed").list() {
        let _ = writeln!(o, "Renamed sheet: {} -> {}", x.get("was").str().unwrap_or(""), x.get("now").str().unwrap_or(""));
    }
    for x in j.get("names").list() {
        let _ = writeln!(o, "Name {}: {} -> {}", x.get("name").str().unwrap_or(""), x.get("was").str().unwrap_or("(none)"), x.get("now").str().unwrap_or("(none)"));
    }
    for s in j.get("sheets").list() {
        let _ = writeln!(o, "\n[{}]", s.get("sheet").str().unwrap_or(""));
        for m in s.get("moved").list() {
            let _ = writeln!(o, "  {} {}", m.get("action").str().unwrap_or(""), m.get("range").str().unwrap_or(""));
            for x in m.get("lost").list() {
                let _ = writeln!(o, "    lost {} {}", x.get("cell").str().unwrap_or(""), x.get("formula_was").str().map_or_else(|| show(x.get("was")), String::from));
            }
        }
        for (k, t) in [("changed", "changed"), ("recalculated", "recalculated"), ("merged", "merged"), ("unmerged", "no longer merged"), ("settings", "settings changed")] {
            if !s.get(k).list().is_empty() {
                let _ = writeln!(o, "  {t}: {}", words(s.get(k)));
            }
        }
        if let Some(v) = s.get("visibility").str() {
            let _ = writeln!(o, "  now {v}");
        }
        for x in s.get("cells").list() {
            let side = |v: &str, f: &str| x.get(f).str().map_or_else(|| show(x.get(v)), |f| format!("{f} = {}", show(x.get(v))));
            let _ = writeln!(o, "    {}: {} -> {}", x.get("cell").str().unwrap_or(""), side("was", "formula_was"), side("now", "formula"));
        }
        for x in s.get("results").list() {
            let _ = writeln!(o, "    {} {}: {} -> {}", x.get("cell").str().unwrap_or(""), x.get("formula").str().unwrap_or(""), show(x.get("was")), show(x.get("now")));
        }
        if let Some(n) = s.get("not_listed").num() {
            let _ = writeln!(o, "    and {n} more cells in these ranges (--details lists more)");
        }
        for x in s.get("formats").list() {
            if let Json::Map(m) = x {
                let l: Vec<String> = m[1..].iter().map(|(k, v)| format!("{} {} -> {}", k.replace('_', " "), show(&v.list()[0]), show(&v.list()[1]))).collect();
                let _ = writeln!(o, "  format of {}: {}", words(x.get("ranges")), l.join(", "));
            }
        }
        if s.get("tables") != &Json::Null {
            let _ = writeln!(o, "  tables: {} -> {}", words(s.get("tables").get("was")), words(s.get("tables").get("now")));
        }
    }
    for x in j.get("files").list() {
        let _ = writeln!(o, "File: {} {}", x.get("action").str().unwrap_or("").replace('_', " "), x.get("path").str().unwrap_or(""));
    }
    o
}
