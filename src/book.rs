//! Workbooks: reading and writing .xlsx and .xlsm. What a macro does not touch is written back as it was.

use crate::ole::{Module, modules};
use crate::style::Styles;
use crate::value::{Val, number};
use crate::xml::{Ev, Node, attr, attrs, escape, read, unescape};
use std::cell::{Cell as Flag, OnceCell};
use std::collections::{BTreeMap, HashMap};
use std::rc::Rc;

pub const ROWS: u32 = 1_048_576;
pub const COLS: u32 = 16_384;

/// A block of cells, both ends included, counted from 0.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct Area {
    pub r0: u32,
    pub c0: u32,
    pub r1: u32,
    pub c1: u32,
}
impl Area {
    pub fn one(r: u32, c: u32) -> Area {
        Area { r0: r, c0: c, r1: r, c1: c }
    }
    pub fn rows(&self) -> u32 {
        self.r1 - self.r0 + 1
    }
    pub fn cols(&self) -> u32 {
        self.c1 - self.c0 + 1
    }
    pub fn size(&self) -> u64 {
        self.rows() as u64 * self.cols() as u64
    }
    pub fn has(&self, r: u32, c: u32) -> bool {
        (self.r0..=self.r1).contains(&r) && (self.c0..=self.c1).contains(&c)
    }
    pub fn meet(&self, o: &Area) -> Option<Area> {
        let a = Area { r0: self.r0.max(o.r0), c0: self.c0.max(o.c0), r1: self.r1.min(o.r1), c1: self.c1.min(o.c1) };
        (a.r0 <= a.r1 && a.c0 <= a.c1).then_some(a)
    }
    pub fn full_cols(&self) -> bool {
        self.r0 == 0 && self.r1 == ROWS - 1
    }
    pub fn full_rows(&self) -> bool {
        self.c0 == 0 && self.c1 == COLS - 1
    }
    pub fn name(&self) -> String {
        Ref { pre: "", area: *self, abs: [false; 4], two: self.size() > 1 }.text()
    }
    pub fn parse(s: &str) -> Option<Area> {
        lex_ref(s).filter(|r| r.1 == s.len() && r.0.pre.is_empty()).map(|r| r.0.area)
    }
}
pub fn col_name(mut c: u32) -> String {
    let mut s = vec![];
    loop {
        s.insert(0, b'A' + (c % 26) as u8);
        if c < 26 {
            return String::from_utf8(s).unwrap();
        }
        c = c / 26 - 1;
    }
}

/// A reference in a formula.
pub struct Ref<'a> {
    /// The sheet as it is written, with its !
    pub pre: &'a str,
    pub area: Area,
    /// $ before the first row, first column, last row, last column.
    pub abs: [bool; 4],
    pub two: bool,
}
impl Ref<'_> {
    pub fn text(&self) -> String {
        let (a, d) = (&self.area, |b: bool| if b { "$" } else { "" });
        let body = if a.full_cols() {
            format!("{}{}:{}{}", d(self.abs[1]), col_name(a.c0), d(self.abs[3]), col_name(a.c1))
        } else if a.full_rows() {
            format!("{}{}:{}{}", d(self.abs[0]), a.r0 + 1, d(self.abs[2]), a.r1 + 1)
        } else {
            let mut s = format!("{}{}{}{}", d(self.abs[1]), col_name(a.c0), d(self.abs[0]), a.r0 + 1);
            if self.two {
                s += &format!(":{}{}{}{}", d(self.abs[3]), col_name(a.c1), d(self.abs[2]), a.r1 + 1);
            }
            s
        };
        format!("{}{body}", self.pre)
    }
    /// The name of the sheet it points at.
    pub fn sheet(&self) -> Option<String> {
        let p = self.pre.strip_suffix('!')?;
        Some(match p.strip_prefix('\'').and_then(|p| p.strip_suffix('\'')) {
            Some(q) => q.replace("''", "'"),
            None => p.into(),
        })
    }
}
fn word(c: u8) -> bool {
    c.is_ascii_alphanumeric() || c == b'_' || c == b'.' || c == b'\\' || c >= 128
}
/// Reads a reference at the start of the text; gives its length too.
pub fn lex_ref(s: &str) -> Option<(Ref<'_>, usize)> {
    let b = s.as_bytes();
    let mut at = 0;
    if b.first() == Some(&b'\'') {
        at = 1;
        loop {
            match (b.get(at)?, b.get(at + 1)) {
                (b'\'', Some(b'\'')) => at += 2,
                (b'\'', _) => break,
                _ => at += 1,
            }
        }
        at += 1;
        if b.get(at) != Some(&b'!') {
            return None;
        }
        at += 1;
    } else {
        let mut n = 0;
        if b.first() == Some(&b'[') {
            n = b.iter().position(|c| *c == b']')? + 1;
        }
        n += b[n..].iter().take_while(|c| word(**c)).count();
        if b.get(n) == Some(&b'!') {
            at = n + 1;
        }
    }
    // One end: $A$1, $A or $1
    type ReferenceEnd = (Option<u32>, Option<u32>, bool, bool, usize);
    let end = |mut i: usize| -> Option<ReferenceEnd> {
        let mut dollar = b.get(i) == Some(&b'$');
        i += dollar as usize;
        let n = b[i..].iter().take_while(|c| c.is_ascii_alphabetic()).count();
        if n > 3 {
            return None;
        }
        let (mut col, mut abs_c) = (None, false);
        if n > 0 {
            col = Some(b[i..i + n].iter().fold(0, |a, c| a * 26 + (c.to_ascii_uppercase() - b'A') as u32 + 1) - 1).filter(|c| *c < COLS);
            col?;
            abs_c = dollar;
            i += n;
            dollar = b.get(i) == Some(&b'$') && b.get(i + 1).is_some_and(|c| c.is_ascii_digit());
            i += dollar as usize;
        }
        let n = b[i..].iter().take_while(|c| c.is_ascii_digit()).count();
        let mut row = None;
        if n > 0 {
            if n > 7 {
                return None;
            }
            row = Some(s[i..i + n].parse::<u32>().ok()?.checked_sub(1)?).filter(|r| *r < ROWS);
            row?;
            i += n;
        }
        (row.is_some() || col.is_some()).then_some((row, col, dollar, abs_c, i))
    };
    let fine = |i: usize| !b.get(i).is_some_and(|c| word(*c) || *c == b'(' || *c == b'!');
    let one = end(at)?;
    if b.get(one.4) == Some(&b':')
        && let Some(two) = end(one.4 + 1)
        && fine(two.4)
        && one.0.is_some() == two.0.is_some()
        && one.1.is_some() == two.1.is_some()
    {
        let (r0, r1) = (one.0.unwrap_or(0), two.0.unwrap_or(ROWS - 1));
        let (c0, c1) = (one.1.unwrap_or(0), two.1.unwrap_or(COLS - 1));
        let area = Area { r0: r0.min(r1), c0: c0.min(c1), r1: r0.max(r1), c1: c0.max(c1) };
        return Some((Ref { pre: &s[..at], area, abs: [one.2, one.3, two.2, two.3], two: true }, two.4));
    }
    let (Some(r), Some(c)) = (one.0, one.1) else { return None };
    fine(one.4).then(|| (Ref { pre: &s[..at], area: Area::one(r, c), abs: [one.2, one.3, one.2, one.3], two: false }, one.4))
}
/// Goes through a formula and writes every reference as `f` gives it; None makes it #REF!
pub fn map_refs(s: &str, mut f: impl FnMut(&mut Ref) -> Option<String>) -> String {
    let (b, mut o, mut i) = (s.as_bytes(), String::with_capacity(s.len() + 8), 0);
    while i < b.len() {
        let from = i;
        if b[i] == b'"' {
            i += 1;
            while i < b.len() && b[i] != b'"' {
                i += 1;
            }
            i = (i + 1).min(b.len());
        } else if word(b[i]) || matches!(b[i], b'$' | b'\'' | b'[') {
            if let Some((mut r, n)) = lex_ref(&s[i..]) {
                i += n;
                o += &f(&mut r).unwrap_or_else(|| format!("{}#REF!", r.pre));
                continue;
            }
            if b[i] == b'[' {
                let mut deep = 0;
                while i < b.len() {
                    deep += (b[i] == b'[') as i32 - (b[i] == b']') as i32;
                    i += 1;
                    if deep == 0 {
                        break;
                    }
                }
            } else if b[i] == b'\'' {
                i += 1;
                i += b[i..].iter().position(|c| *c == b'\'').map_or(b.len() - i, |n| n + 1);
            } else {
                i += 1;
                i += b[i..].iter().take_while(|c| word(**c)).count();
            }
        } else {
            i += 1;
        }
        o += &s[from..i];
    }
    o
}
/// A formula as it reads after a copy `dr` rows down and `dc` columns right.
pub fn moved(s: &str, dr: i64, dc: i64) -> String {
    if dr == 0 && dc == 0 {
        return s.into();
    }
    map_refs(s, |r| {
        let go = |v: u32, abs: bool, d: i64, max: u32| if abs { Some(v) } else { u32::try_from(v as i64 + d).ok().filter(|v| *v < max) };
        let (rows, cols) = (r.area.full_cols(), r.area.full_rows());
        let a = Area { r0: go(r.area.r0, r.abs[0] || rows, dr, ROWS)?, r1: go(r.area.r1, r.abs[2] || rows, dr, ROWS)?, c0: go(r.area.c0, r.abs[1] || cols, dc, COLS)?, c1: go(r.area.c1, r.abs[3] || cols, dc, COLS)? };
        r.area = a;
        Some(r.text())
    })
}
/// Where a block ends up when cells go in at `at` (n > 0) or are taken out (n < 0), down or to the right.
pub fn shifted(a: Area, at: &Area, down: bool, delete: bool) -> Option<Area> {
    let (lo, hi, from, n) = if down { (a.r0, a.r1, at.r0, at.rows()) } else { (a.c0, a.c1, at.c0, at.cols()) };
    let inside = if down { a.c0 >= at.c0 && a.c1 <= at.c1 && !a.full_cols() } else { a.r0 >= at.r0 && a.r1 <= at.r1 && !a.full_rows() };
    if !inside {
        return Some(a);
    }
    let max = if down { ROWS } else { COLS } - 1;
    let (lo, hi) = if delete {
        if lo >= from && hi < from + n {
            return None;
        }
        (if lo >= from + n { lo - n } else { lo.min(from) }, if hi >= from + n { hi - n } else if hi >= from { from - 1 } else { hi })
    } else {
        (if lo >= from { (lo + n).min(max) } else { lo }, if hi >= from { (hi + n).min(max) } else { hi })
    };
    Some(if down { Area { r0: lo, r1: hi, ..a } } else { Area { c0: lo, c1: hi, ..a } })
}

#[derive(Debug)]
pub struct Formula {
    /// Without the =
    pub text: Rc<str>,
    /// The cells that an array formula fills.
    pub array: Flag<Option<Area>>,
    /// It fills as many cells as its result needs, as Formula2 does.
    pub spill: bool,
    pub fx: OnceCell<Option<Rc<crate::calc::Fx>>>,
    /// When its value was last worked out; u64::MAX: right now.
    pub seen: Flag<u64>,
}
impl Formula {
    pub fn new(text: &str) -> Rc<Formula> {
        Formula::kept(text, None, 0)
    }
    /// One that fills as many cells as it needs, from this one on.
    pub fn flowing(text: &str, r: u32, c: u32) -> Rc<Formula> {
        Rc::new(Formula {
            text: text.into(),
            array: Flag::new(Some(Area::one(r, c))),
            spill: true,
            fx: OnceCell::new(),
            seen: Flag::new(0),
        })
    }
    fn kept(text: &str, array: Option<Area>, seen: u64) -> Rc<Formula> {
        Rc::new(Formula {
            text: text.into(),
            array: Flag::new(array),
            spill: false,
            fx: OnceCell::new(),
            seen: Flag::new(seen),
        })
    }
}
#[derive(Clone, Debug)]
pub struct Cell {
    pub v: Val,
    pub style: u32,
    pub f: Option<Rc<Formula>>,
}
pub const BLANK: Cell = Cell { v: Val::Empty, style: 0, f: None };

#[derive(Clone, Default, Debug)]
pub struct Row {
    pub height: Option<f64>,
    pub hidden: bool,
    pub style: Option<u32>,
    /// Other attributes, as they were.
    rest: String,
}
#[derive(Clone, Debug)]
pub struct Col {
    pub from: u32,
    pub to: u32,
    pub width: Option<f64>,
    pub hidden: bool,
    pub style: u32,
    rest: String,
}
#[derive(Clone, Debug)]
pub struct Table {
    pub name: String,
    pub area: Area,
    pub cols: Vec<String>,
    pub head: bool,
    pub total: bool,
    path: String,
    pub dirty: bool,
}
#[derive(Clone, Default)]
pub struct Sheet {
    pub name: String,
    /// The name of its module.
    pub code: String,
    pub book: usize,
    pub gone: bool,
    /// 0 seen, 1 hidden, 2 very hidden
    pub hidden: u8,
    pub rows: Vec<Vec<Cell>>,
    pub info: BTreeMap<u32, Row>,
    pub cols: Vec<Col>,
    pub merges: Vec<Area>,
    /// Has it formulas that fill the cells beside them?
    pub spills: bool,
    /// The number by which the file marks their first cells.
    cm: u32,
    pub tables: Vec<Table>,
    /// The other parts of its XML by name, in order.
    pub parts: Vec<(String, String)>,
    head: String,
    path: String,
    rid: String,
    id: u32,
    pub dirty: bool,
    pub select: Option<Vec<Area>>,
}
#[derive(Clone, Debug)]
pub struct Name {
    pub name: String,
    /// The sheet it belongs to, else the whole workbook.
    pub sheet: Option<usize>,
    pub text: String,
    rest: String,
}
pub struct Book {
    pub name: String,
    pub code: String,
    pub sheets: Vec<usize>,
    pub names: Vec<Name>,
    pub styles: Styles,
    pub active: usize,
    pub mods: Vec<Module>,
    pub closed: bool,
    /// Sheets or names changed.
    pub dirty: bool,
    strings: Vec<(Rc<str>, String)>,
    files: Vec<(String, Vec<u8>)>,
    main: String,
    pub date1904: bool,
}
#[derive(Default)]
pub struct World {
    pub books: Vec<Book>,
    pub sheets: Vec<Sheet>,
    /// Goes up with every change that formulas may see.
    pub version: u64,
    /// The workbook as it was, if a report of the changes is wanted.
    pub before: Option<Box<crate::change::Before>>,
}
impl Book {
    /// The files inside the workbook, by path.
    pub fn parts(&self) -> &[(String, Vec<u8>)] {
        &self.files
    }
    /// The parts that a report of the changes needs.
    pub fn outline(&self) -> Book {
        Book {
            name: self.name.clone(), code: String::new(), sheets: self.sheets.clone(), names: self.names.clone(), styles: Styles::new("<styleSheet></styleSheet>", "").unwrap(), active: self.active,
            mods: vec![], closed: self.closed, dirty: false, strings: vec![], files: vec![], main: String::new(), date1904: self.date1904,
        }
    }
}

const HEAD: &str = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#;
const PARTS: &str = "sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects controls webPublishItems tableParts extLst";
const TOP: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

impl Sheet {
    pub(crate) fn closed(book: usize) -> Self {
        Self { gone: true, book, ..Self::default() }
    }

    pub fn cell(&self, r: u32, c: u32) -> &Cell {
        self.rows.get(r as usize).and_then(|x| x.get(c as usize)).unwrap_or(&BLANK)
    }
    /// The style a cell has, or would get from its row or column.
    pub fn style(&self, r: u32, c: u32) -> u32 {
        if let Some(x) = self.rows.get(r as usize).and_then(|x| x.get(c as usize)) {
            return x.style;
        }
        self.empty_style(r, c)
    }
    fn empty_style(&self, r: u32, c: u32) -> u32 {
        if let Some(s) = self.info.get(&r).and_then(|i| i.style) {
            return s;
        }
        self.col(c).map_or(0, |c| c.style)
    }
    pub fn col(&self, c: u32) -> Option<&Col> {
        self.cols.iter().find(|x| x.from <= c && c <= x.to)
    }
    /// A cell that can be written to.
    pub fn at(&mut self, r: u32, c: u32) -> &mut Cell {
        self.dirty = true;
        let (r, c) = (r as usize, c as usize);
        if self.rows.len() <= r {
            self.rows.resize_with(r + 1, Vec::new);
        }
        let had = self.rows[r].len();
        if had <= c {
            let plain = self.cols.iter().all(|c| c.style == 0) && self.info.get(&(r as u32)).is_none_or(|i| i.style.is_none());
            for k in had..=c {
                let style = if plain { 0 } else { self.empty_style(r as u32, k as u32) };
                self.rows[r].push(Cell { style, ..BLANK });
            }
        }
        &mut self.rows[r][c]
    }
    /// The block that holds everything there is.
    pub fn used(&self) -> Option<Area> {
        let mut a: Option<Area> = None;
        for (r, row) in self.rows.iter().enumerate() {
            let full = |c: &Cell| !matches!(c.v, Val::Empty) || c.f.is_some() || c.style != 0;
            if let Some(first) = row.iter().position(full) {
                let last = row.iter().rposition(full).unwrap() as u32;
                let (r, first) = (r as u32, first as u32);
                a = Some(a.map_or(Area { r0: r, c0: first, r1: r, c1: last }, |a| Area { r0: a.r0, c0: a.c0.min(first), r1: r, c1: a.c1.max(last) }));
            }
        }
        a
    }
    /// The part of an area where cells exist at all.
    pub fn clip(&self, a: &Area) -> Option<Area> {
        let r1 = a.r1.min((self.rows.len() as u32).checked_sub(1)?);
        if a.r0 > r1 {
            return None;
        }
        let wide = self.rows[a.r0 as usize..=r1 as usize].iter().map(|r| r.len()).max().unwrap_or(0) as u32;
        let c1 = a.c1.min(wide.checked_sub(1)?);
        (a.c0 <= c1).then_some(Area { r1, c1, ..*a })
    }
    pub fn part(&self, n: &str) -> Option<&str> {
        self.parts.iter().find(|p| p.0 == n).map(|p| &p.1[..])
    }
    /// Puts a part of the XML in its place; empty takes it away.
    pub fn set_part(&mut self, n: &str, x: String) {
        self.dirty = true;
        self.parts.retain(|p| p.0 != n);
        if x.is_empty() {
            return;
        }
        let place = |n: &str| PARTS.split(' ').position(|p| p == n).unwrap_or(99);
        let i = self.parts.iter().position(|p| place(&p.0) > place(n)).unwrap_or(self.parts.len());
        self.parts.insert(i, (n.into(), x));
    }
    /// Gives columns their own entry, so that they can be changed.
    pub fn split_cols(&mut self, from: u32, to: u32, f: impl Fn(&mut Col)) {
        self.dirty = true;
        let (mut o, mut next) = (vec![], from);
        for c in std::mem::take(&mut self.cols) {
            if c.to < from || c.from > to {
                o.push(c);
                continue;
            }
            if c.from < from {
                o.push(Col { to: from - 1, ..c.clone() });
            }
            let (a, b) = (c.from.max(from), c.to.min(to));
            if next < a {
                o.push(Col { from: next, to: a - 1, width: None, hidden: false, style: 0, rest: String::new() });
            }
            next = b + 1;
            if c.to > to {
                o.push(Col { from: to + 1, ..c.clone() });
            }
            o.push(Col { from: a, to: b, ..c });
        }
        if next <= to {
            o.push(Col { from: next, to, width: None, hidden: false, style: 0, rest: String::new() });
        }
        o.iter_mut().filter(|c| c.from >= from && c.to <= to).for_each(f);
        o.sort_by_key(|c| c.from);
        o.retain(|c| c.width.is_some() || c.hidden || c.style != 0 || !c.rest.is_empty());
        self.cols = o;
    }

    fn read(&mut self, x: &str, strings: &[(Rc<str>, String)]) {
        let mut e = read(x);
        // Shared formulas: their text and where it stands.
        let mut shared: HashMap<&str, (Rc<str>, u32, u32)> = HashMap::new();
        while let Some(ev) = e.next() {
            let Ev::Open(name, a, end) = ev else { continue };
            if name == "worksheet" {
                let from = x[..e.at].rfind('<').unwrap_or(0);
                self.head = x[from..e.at].into();
                continue;
            }
            let from = x[..e.at].rfind('<').unwrap_or(0);
            match name {
                "sheetData" if !end => {
                    self.cells(&mut e, strings, &mut shared);
                    continue;
                }
                "sheetData" | "dimension" => {}
                "cols" if !end => {
                    for ev in e.by_ref() {
                        match ev {
                            Ev::Open(_, a, _) => {
                                let n = |k: &str| attr(a, k).and_then(|v| v.parse::<f64>().ok());
                                let (Some(from), Some(to)) = (n("min"), n("max")) else { continue };
                                let rest: String = attrs(a).filter(|(k, _)| !matches!(*k, "min" | "max" | "width" | "hidden" | "style" | "customWidth")).map(|(k, v)| format!(" {k}=\"{v}\"")).collect();
                                let to = (to as u32).min(COLS);
                                if from >= 1.0 && from as u32 <= to {
                                    self.cols.push(Col { from: from as u32 - 1, to: to - 1, width: n("width"), hidden: yes(attr(a, "hidden")), style: n("style").unwrap_or(0.0) as u32, rest });
                                }
                            }
                            Ev::Close("cols") => break,
                            _ => {}
                        }
                    }
                }
                "mergeCells" if !end => {
                    for ev in e.by_ref() {
                        match ev {
                            Ev::Open(_, a, _) => self.merges.extend(attr(a, "ref").and_then(Area::parse)),
                            Ev::Close("mergeCells") => break,
                            _ => {}
                        }
                    }
                }
                _ => {
                    if name == "sheetPr" {
                        self.code = attr(a, "codeName").map(unescape).unwrap_or_default();
                    }
                    if !end {
                        e.skip_element();
                    }
                    self.parts.push((name.into(), x[from..e.at].into()));
                }
            }
        }
        self.dirty = false;
    }
    fn cells<'a>(&mut self, e: &mut crate::xml::Xml<'a>, strings: &[(Rc<str>, String)], shared: &mut HashMap<&'a str, (Rc<str>, u32, u32)>) {
        let (mut r, mut c) = (0u32, 0u32);
        let mut arrays = vec![];
        while let Some(ev) = e.next() {
            match ev {
                Ev::Open("row", a, _) => {
                    let mut info = Row::default();
                    let mut custom = false;
                    for (k, v) in attrs(a) {
                        match k {
                            "r" => r = v.parse::<u32>().unwrap_or(r + 1).clamp(1, ROWS) - 1,
                            "ht" => info.height = v.parse().ok(),
                            "hidden" => info.hidden = yes(Some(v)),
                            "s" => info.style = v.parse().ok(),
                            "customFormat" => custom = yes(Some(v)),
                            "spans" => {}
                            _ => info.rest += &format!(" {k}=\"{v}\""),
                        }
                    }
                    if !custom {
                        info.style = None;
                    }
                    if info.height.is_some() || info.hidden || info.style.is_some() || !info.rest.is_empty() {
                        self.info.insert(r, info);
                    }
                    c = 0;
                }
                Ev::Close("row") => r += 1,
                Ev::Close("sheetData") => return self.share(arrays),
                Ev::Open("c", a, end) => {
                    let (mut t, mut style, mut spills) = ("n", 0, false);
                    for (k, v) in attrs(a) {
                        match k {
                            "r" => {
                                if let Some(x) = Area::parse(v) {
                                    (r, c) = (x.r0, x.c0);
                                }
                            }
                            "t" => t = v,
                            "s" => style = v.parse().unwrap_or(0),
                            // Its size is not fixed, unlike that of an array formula of old.
                            "cm" => {
                                spills = true;
                                self.cm = v.parse().unwrap_or(0);
                            }
                            _ => {}
                        }
                    }
                    let (mut v, mut f, mut own, mut text) = (Val::Empty, None, false, String::new());
                    if !end {
                        loop {
                            match e.next() {
                                Some(Ev::Open("f", a, end)) => {
                                    let body = if end { "" } else if let Some(Ev::Text(t)) = e.next() { t } else { "" };
                                    let full: Rc<str> = unescape(body).into();
                                    let kind = attr(a, "t");
                                    let si = attr(a, "si").unwrap_or("");
                                    let full: Rc<str> = match kind {
                                        Some("shared") if !full.is_empty() => {
                                            shared.insert(si, (full.clone(), r, c));
                                            full
                                        }
                                        Some("shared") => shared.get(si).map_or("".into(), |(s, r0, c0)| moved(s, r as i64 - *r0 as i64, c as i64 - *c0 as i64).into()),
                                        _ => full,
                                    };
                                    let array = if kind == Some("array") { attr(a, "ref").and_then(Area::parse) } else { None };
                                    if !full.is_empty() {
                                        let full = crate::prefix::shown(&full);
                                        f = Some(if spills && array.is_some() {
                                            self.spills = true;
                                            Rc::new(Formula {
                                                text: full.into(),
                                                array: Flag::new(array),
                                                spill: true,
                                                fx: OnceCell::new(),
                                                seen: Flag::new(1),
                                            })
                                        } else {
                                            Formula::kept(&full, array, 1)
                                        });
                                    }
                                }
                                Some(Ev::Open("v", _, false)) => {
                                    if let Some(Ev::Text(x)) = e.next() {
                                        v = match t {
                                            "s" => x.trim().parse::<usize>().ok().and_then(|i| strings.get(i)).map_or(Val::Empty, |s| Val::Str(s.0.clone())),
                                            "str" => unescape(x).into(),
                                            "b" => Val::Bool(x == "1"),
                                            "e" => Val::Err(crate::calc::err_code(x)),
                                            "d" => crate::format::read_date(x).map_or_else(|| x.into(), Val::Double),
                                            _ => x.trim().parse().map_or(Val::Empty, Val::Double),
                                        };
                                    }
                                }
                                Some(Ev::Open("t", _, false)) if t == "inlineStr" => own = true,
                                Some(Ev::Open("rPh", _, false)) => e.skip_element(),
                                Some(Ev::Text(x)) if own => text += &unescape(x),
                                Some(Ev::Close("t")) => own = false,
                                Some(Ev::Close("c")) | None => break,
                                _ => {}
                            }
                        }
                    }
                    if t == "inlineStr" {
                        v = text.into();
                    }
                    if let Some(f) = f.as_ref().filter(|f| {
                        f.array
                            .get()
                            .is_some_and(|a| a.size() > 1 && a.size() <= 1 << 20)
                    }) {
                        arrays.push(f.clone());
                    }
                    let row = r as usize;
                    if self.rows.len() <= row {
                        self.rows.resize_with(row + 1, Vec::new);
                    }
                    let row = &mut self.rows[row];
                    if row.len() < c as usize {
                        row.resize(c as usize, BLANK);
                    }
                    let cell = Cell { v, style, f };
                    if row.len() == c as usize { row.push(cell) } else { row[c as usize] = cell }
                    c = (c + 1).min(COLS - 1);
                }
                _ => {}
            }
        }
    }
    /// The file names an array formula in its first cell only.
    fn share(&mut self, arrays: Vec<Rc<Formula>>) {
        for f in arrays {
            let Some(a) = f.array.get() else { continue };
            if self.rows.len() <= a.r1 as usize {
                self.rows.resize_with(a.r1 as usize + 1, Vec::new);
            }
            for row in &mut self.rows[a.r0 as usize..=a.r1 as usize] {
                if row.len() <= a.c1 as usize {
                    row.resize(a.c1 as usize + 1, BLANK);
                }
                for x in &mut row[a.c0 as usize..=a.c1 as usize] {
                    x.f.get_or_insert_with(|| f.clone());
                }
            }
        }
    }
    fn xml(&self, index: &HashMap<*const u8, usize>, extra: &mut Strings, cm: u32) -> String {
        let mut o = String::with_capacity(self.rows.len() * 64 + 1000);
        o += TOP;
        o += if self.head.is_empty() { HEAD } else { &self.head };
        let place = |n: &str| PARTS.split(' ').position(|p| p == n).unwrap_or(99);
        let mut own = vec!["cols", "sheetData", "mergeCells"];
        for p in self.parts.iter().map(|p| (&p.0[..], &p.1[..])).chain([("", "")]) {
            while !own.is_empty() && (p.0.is_empty() || place(own[0]) < place(p.0)) {
                match own.remove(0) {
                    "cols" if !self.cols.is_empty() => {
                        o += "<cols>";
                        for c in &self.cols {
                            o += &format!("<col min=\"{}\" max=\"{}\" width=\"{}\"", c.from + 1, c.to + 1, c.width.unwrap_or(9.140625));
                            if c.style != 0 {
                                o += &format!(" style=\"{}\"", c.style);
                            }
                            if c.hidden {
                                o += " hidden=\"1\"";
                            }
                            if c.width.is_some() {
                                o += " customWidth=\"1\"";
                            }
                            o += &c.rest;
                            o += "/>";
                        }
                        o += "</cols>";
                    }
                    "sheetData" => self.write_cells(&mut o, index, extra, cm),
                    "mergeCells" if !self.merges.is_empty() => {
                        o += &format!("<mergeCells count=\"{}\">", self.merges.len());
                        self.merges.iter().for_each(|m| o += &format!("<mergeCell ref=\"{}\"/>", m.name()));
                        o += "</mergeCells>";
                    }
                    _ => {}
                }
            }
            o += p.1;
        }
        o + "</worksheet>"
    }
    fn write_cells(
        &self,
        o: &mut String,
        index: &HashMap<*const u8, usize>,
        extra: &mut Strings,
        cm: u32,
    ) {
        use std::fmt::Write;
        *o += "<sheetData>";
        let mut infos = self.info.iter().peekable();
        let names: Vec<String> = (0..self.rows.iter().map(|r| r.len()).max().unwrap_or(0) as u32).map(col_name).collect();
        let none = vec![];
        let mut r = 0u32;
        loop {
            // Rows that only have a height may lie below the last cells.
            if r as usize >= self.rows.len() {
                match infos.peek() {
                    Some((k, _)) => r = r.max(**k),
                    None => break,
                }
            }
            let row = self.rows.get(r as usize).unwrap_or(&none);
            let info = infos.next_if(|i| *i.0 == r).map(|i| i.1);
            // Blank cells need writing only where they differ from what the row or column gives.
            let full = |c: &Cell| c.style != 0 || c.f.is_some() || !matches!(c.v, Val::Empty);
            if info.is_none() && !row.iter().any(full) {
                r += 1;
                continue;
            }
            let _ = write!(o, "<row r=\"{}\"", r + 1);
            if let Some(i) = info {
                if let Some(h) = i.height {
                    let _ = write!(o, " ht=\"{h}\"");
                    if !i.rest.contains("customHeight") {
                        *o += " customHeight=\"1\"";
                    }
                }
                if i.hidden {
                    *o += " hidden=\"1\"";
                }
                if let Some(s) = i.style {
                    let _ = write!(o, " s=\"{s}\" customFormat=\"1\"");
                }
                *o += &i.rest;
            }
            *o += ">";
            for (c, x) in row.iter().enumerate() {
                if !full(x) && !(info.is_some_and(|i| i.style.is_some()) || self.cols.iter().any(|k| k.style != 0)) {
                    continue;
                }
                let _ = write!(o, "<c r=\"{}{}\"", names[c], r + 1);
                if x.style != 0 {
                    let _ = write!(o, " s=\"{}\"", x.style);
                }
                if cm > 0
                    && x.f.is_some()
                    && crate::calc::own(x, r, c as u32).is_some_and(|f| f.spill)
                {
                    let _ = write!(o, " cm=\"{cm}\"");
                }
                let v = match &x.v {
                    Val::Empty => String::new(),
                    Val::Str(s) if x.f.is_some() => {
                        *o += " t=\"str\"";
                        escape(s)
                    }
                    Val::Str(s) => {
                        *o += " t=\"s\"";
                        index.get(&s.as_ptr()).copied().unwrap_or_else(|| extra.add(s)).to_string()
                    }
                    Val::Bool(b) => {
                        *o += " t=\"b\"";
                        (*b as u8).to_string()
                    }
                    Val::Err(n) => {
                        *o += " t=\"e\"";
                        crate::calc::err_text(*n).into()
                    }
                    v => {
                        let n = v.num().unwrap_or(0.0);
                        if n.abs() >= 1e21 || n != 0.0 && n.abs() < 1e-7 { format!("{n:E}") } else { n.to_string() }
                    }
                };
                *o += ">";
                // Of an array formula only the first cell says what it is.
                if let Some(f) =
                    x.f.as_ref()
                        .filter(|f| f.array.get().is_none_or(|a| (a.r0, a.c0) == (r, c as u32)))
                {
                    let formula = escape(&crate::prefix::stored(&f.text, f.spill && cm > 0));
                    if let Some(a) = f.array.get() {
                        let _ = write!(o, "<f t=\"array\" ref=\"{}\">{formula}</f>", a.name());
                    } else {
                        let _ = write!(o, "<f>{formula}</f>");
                    }
                }
                if !v.is_empty() || matches!(x.v, Val::Str(_)) {
                    let _ = write!(o, "<v>{v}</v>");
                }
                *o += "</c>";
            }
            *o += "</row>";
            r += 1;
        }
        *o += "</sheetData>";
    }
}

const METADATA: &str = r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#;
/// Strings that were not in the file.
struct Strings {
    first: usize,
    new: Vec<Rc<str>>,
    known: HashMap<Rc<str>, usize>,
}
impl Strings {
    fn add(&mut self, s: &Rc<str>) -> usize {
        if let Some(i) = self.known.get(s) {
            return *i;
        }
        let i = self.first + self.new.len();
        self.new.push(s.clone());
        self.known.insert(s.clone(), i);
        i
    }
}

fn yes(v: Option<&str>) -> bool {
    matches!(v, Some("1" | "true"))
}
/// The path of a target that stands in the .rels of `from`.
fn join(from: &str, to: &str) -> String {
    if let Some(t) = to.strip_prefix('/') {
        return t.into();
    }
    let mut p: Vec<&str> = from.split('/').collect();
    p.pop();
    for s in to.split('/') {
        match s {
            ".." => drop(p.pop()),
            "." => {}
            s => p.push(s),
        }
    }
    p.join("/")
}
fn rels_of(path: &str) -> String {
    let (d, f) = path.rsplit_once('/').unwrap_or(("", path));
    if d.is_empty() { format!("_rels/{f}.rels") } else { format!("{d}/_rels/{f}.rels") }
}
struct Rel {
    id: String,
    kind: String,
    to: String,
}
fn rels(files: &[(String, Vec<u8>)], path: &str) -> Vec<Rel> {
    let x = text(files, &rels_of(path)).unwrap_or_default();
    read(&x)
        .filter_map(|e| match e {
            Ev::Open("Relationship", a, _) => Some(Rel { id: attr(a, "Id")?.into(), kind: attr(a, "Type")?.rsplit('/').next()?.into(), to: join(path, &unescape(attr(a, "Target")?)) }),
            _ => None,
        })
        .collect()
}
fn text(files: &[(String, Vec<u8>)], path: &str) -> Option<String> {
    let b = &files.iter().find(|f| f.0.eq_ignore_ascii_case(path))?.1;
    Some(String::from_utf8_lossy(b.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(b)).into_owned())
}
fn put(files: &mut Vec<(String, Vec<u8>)>, path: &str, x: String) {
    match files.iter_mut().find(|f| f.0.eq_ignore_ascii_case(path)) {
        Some(f) => f.1 = x.into_bytes(),
        None => files.push((path.into(), x.into_bytes())),
    }
}

impl World {
    pub fn blank(&mut self, name: &str) -> usize {
        const NS: &str = "http://schemas.openxmlformats.org";
        let files: Vec<(String, Vec<u8>)> = [
            ("[Content_Types].xml", format!("{TOP}<Types xmlns=\"{NS}/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/></Types>")),
            ("_rels/.rels", format!("{TOP}<Relationships xmlns=\"{NS}/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{NS}/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>")),
            ("xl/workbook.xml", format!("{TOP}<workbook xmlns=\"{NS}/spreadsheetml/2006/main\" xmlns:r=\"{NS}/officeDocument/2006/relationships\"><workbookPr codeName=\"ThisWorkbook\"/><sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>")),
            ("xl/_rels/workbook.xml.rels", format!("{TOP}<Relationships xmlns=\"{NS}/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{NS}/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"rId2\" Type=\"{NS}/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>")),
            ("xl/worksheets/sheet1.xml", format!("{TOP}{HEAD}<sheetPr codeName=\"Sheet1\"/><sheetData/></worksheet>")),
            ("xl/styles.xml", format!("{TOP}<styleSheet xmlns=\"{NS}/spreadsheetml/2006/main\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts><fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills><borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs><cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs></styleSheet>")),
        ]
        .map(|(n, x)| (n.to_string(), x.into_bytes()))
        .into();
        self.open_files(files, name).unwrap()
    }
    pub fn open(&mut self, b: &[u8], name: &str) -> Result<usize, String> {
        if b.starts_with(b"\xD0\xCF\x11\xE0") {
            return Err("this is an old .xls file or one with a password: save it as .xlsm in Excel first".into());
        }
        let files = crate::zip::read(b).ok_or("this is not an .xlsx or .xlsm file")?;
        self.open_files(files, name)
    }
    fn open_files(&mut self, files: Vec<(String, Vec<u8>)>, name: &str) -> Result<usize, String> {
        let main = rels(&files, "").into_iter().find(|r| r.kind == "officeDocument").map(|r| r.to).ok_or("this file holds no workbook")?;
        if main.ends_with(".bin") {
            return Err("binary workbooks (.xlsb) are not supported: save it as .xlsm in Excel first".into());
        }
        let x = text(&files, &main).ok_or("this file holds no workbook")?;
        let links = rels(&files, &main);
        let of = |kind: &str| links.iter().find(|r| r.kind == kind).and_then(|r| text(&files, &r.to)).unwrap_or_default();
        let id = self.books.len();
        let mut strings = vec![];
        let shared = of("sharedStrings");
        let mut e = read(&shared);
        while let Some(ev) = e.next() {
            if let Ev::Open("si", _, end) = ev {
                let from = shared[..e.at].rfind('<').unwrap();
                let (mut t, mut on) = (String::new(), false);
                if !end {
                    loop {
                        match e.next() {
                            Some(Ev::Open("t", _, end)) => on = !end,
                            Some(Ev::Open("rPh", _, false)) => e.skip_element(),
                            Some(Ev::Text(x)) if on => t += &unescape(x),
                            Some(Ev::Close("t")) => on = false,
                            Some(Ev::Close("si")) | None => break,
                            _ => {}
                        }
                    }
                }
                strings.push((Rc::from(t), shared[from..e.at].to_string()));
            }
        }
        let styles = Styles::new(&of("styles"), &of("theme")).or_else(|| Styles::new("<styleSheet></styleSheet>", "")).ok_or("no styles")?;
        let mods = links.iter().find(|r| r.kind == "vbaProject").and_then(|r| files.iter().find(|f| f.0.eq_ignore_ascii_case(&r.to))).and_then(|f| modules(&f.1)).unwrap_or_default();
        let mut b = Book { name: name.into(), code: "ThisWorkbook".into(), sheets: vec![], names: vec![], styles, active: 0, mods, closed: false, dirty: false, strings, files, main: main.clone(), date1904: false };
        let mut locals = vec![];
        let mut e = read(&x);
        while let Some(ev) = e.next() {
            match ev {
                Ev::Open("workbookPr", a, _) => {
                    // Excel can include another workbookPr inside AlternateContent.
                    if let Some(date_system) = attr(a, "date1904") {
                        b.date1904 = yes(Some(date_system));
                    }
                    if let Some(c) = attr(a, "codeName") {
                        b.code = unescape(c);
                    }
                }
                Ev::Open("workbookView", a, _) => b.active = attr(a, "activeTab").and_then(|n| n.parse().ok()).unwrap_or(0),
                Ev::Open("sheet", a, _) => {
                    let rid = attrs(a).find(|(k, _)| *k == "id" || k.ends_with(":id")).map_or("", |a| a.1);
                    let Some(rel) = links.iter().find(|r| r.id == rid) else { continue };
                    let mut s = Sheet { name: unescape(attr(a, "name").unwrap_or("Sheet")), book: id, path: rel.to.clone(), rid: rid.into(), id: attr(a, "sheetId").and_then(|n| n.parse().ok()).unwrap_or(1), hidden: match attr(a, "state") { Some("hidden") => 1, Some("veryHidden") => 2, _ => 0 }, ..Default::default() };
                    if rel.kind == "worksheet" {
                        s.read(&text(&b.files, &rel.to).unwrap_or_default(), &b.strings);
                        for t in rels(&b.files, &rel.to).iter().filter(|r| r.kind == "table") {
                            s.tables.extend(text(&b.files, &t.to).and_then(|x| table(&x, &t.to)));
                        }
                    }
                    if s.code.is_empty() {
                        s.code = s.name.clone();
                    }
                    b.sheets.push(self.sheets.len());
                    self.sheets.push(s);
                }
                Ev::Open("definedName", a, false) => {
                    let rest = attrs(a).filter(|(k, _)| !matches!(*k, "name" | "localSheetId")).map(|(k, v)| format!(" {k}=\"{v}\"")).collect();
                    let body = match e.next() { Some(Ev::Text(t)) => unescape(t), _ => String::new() };
                    b.names.push(Name { name: unescape(attr(a, "name").unwrap_or("")), sheet: None, text: body, rest });
                    locals.push(attr(a, "localSheetId").and_then(|n| n.parse::<usize>().ok()));
                }
                _ => {}
            }
        }
        if b.sheets.is_empty() {
            return Err("this workbook has no sheets".into());
        }
        for (n, l) in b.names.iter_mut().zip(locals) {
            n.sheet = l.and_then(|l| b.sheets.get(l).copied());
        }
        b.active = b.sheets[b.active.min(b.sheets.len() - 1)];
        self.version = self.version.max(1);
        self.books.push(b);
        Ok(id)
    }

    pub fn find_sheet(&self, book: usize, name: &str) -> Option<usize> {
        let low = name.to_lowercase();
        self.books[book].sheets.iter().copied().find(|s| self.sheets[*s].name.to_lowercase() == low)
    }
    pub fn add_sheet(&mut self, book: usize, at: usize, from: Option<usize>) -> usize {
        let free = |w: &World, n: &str| w.find_sheet(book, n).is_none();
        let id = 1 + self.books[book].sheets.iter().map(|s| self.sheets[*s].id).max().unwrap_or(0);
        let mut s = match from {
            Some(f) => {
                let mut s = self.sheets[f].clone();
                // Formulas know the sheet that they stand on, so each needs one of its own.
                let mut own = HashMap::<*const Formula, Rc<Formula>>::new();
                for x in s.rows.iter_mut().flatten().filter_map(|x| x.f.as_mut()) {
                    let new = own
                        .entry(Rc::as_ptr(x))
                        .or_insert_with(|| {
                            Rc::new(Formula {
                                text: x.text.clone(),
                                array: x.array.clone(),
                                spill: x.spill,
                                fx: OnceCell::new(),
                                seen: Flag::new(0),
                            })
                        })
                        .clone();
                    *x = new;
                }
                // Drawings and tables belong to the first one only.
                s.parts.retain(|p| !matches!(&p.0[..], "drawing" | "legacyDrawing" | "legacyDrawingHF" | "drawingHF" | "picture" | "oleObjects" | "controls" | "tableParts" | "hyperlinks" | "pageSetup"));
                s.tables.clear();
                if self.sheets[f].book != book {
                    let old = std::mem::replace(&mut self.books[book].styles, Styles::new("<styleSheet></styleSheet>", "").unwrap());
                    let mut new = old;
                    let mut map: HashMap<u32, u32> = HashMap::new();
                    let src = &self.books[self.sheets[f].book].styles;
                    let mut go = |x: u32| *map.entry(x).or_insert_with(|| new.import(src, x));
                    s.rows.iter_mut().flatten().for_each(|c| c.style = go(c.style));
                    s.cols.iter_mut().for_each(|c| c.style = go(c.style));
                    s.info.values_mut().for_each(|i| i.style = i.style.map(&mut go));
                    self.books[book].styles = new;
                }
                let base = s.name.clone();
                s.name = (2..).map(|n| format!("{} ({n})", base.chars().take(27).collect::<String>())).find(|n| free(self, n)).unwrap();
                if self.sheets[f].book != book && free(self, &base) {
                    s.name = base;
                }
                s
            }
            None => Sheet { name: (self.books[book].sheets.len() + 1..).map(|n| format!("Sheet{n}")).chain((1..).map(|n| format!("Sheet{n}"))).find(|n| free(self, n)).unwrap(), ..Default::default() },
        };
        if from.is_none()
            && let Some(n) = (1..).map(|n| format!("Sheet{n}")).find(|n| free(self, n) && self.books[book].sheets.iter().all(|s| self.sheets[*s].code != *n))
        {
            s.name = n;
        }
        s.code = String::new();
        for p in s.parts.iter_mut().filter(|p| p.0 == "sheetPr") {
            if let Some(c) = attr(p.1.trim_start_matches("<sheetPr").split('>').next().unwrap_or(""), "codeName").map(|c| format!(" codeName=\"{c}\"")) {
                p.1 = p.1.replacen(&c, "", 1);
            }
        }
        (s.book, s.id, s.path, s.rid, s.dirty, s.gone, s.hidden) = (book, id, String::new(), String::new(), true, false, 0);
        self.sheets.push(s);
        let n = self.sheets.len() - 1;
        self.settle(n);
        self.books[book].sheets.insert(at, n);
        self.books[book].dirty = true;
        self.version += 1;
        n
    }

    /// Makes room for a new part of the file; gives its path and the id that `from` knows it by.
    fn new_part(b: &mut Book, from: &str, stem: &str, kind: &str, ct: &str) -> (String, String) {
        let dir = b.main.rsplit_once('/').map_or(String::new(), |d| format!("{}/", d.0));
        let path = (1..).map(|n| format!("{dir}{stem}{n}.xml")).find(|p| !b.files.iter().any(|f| f.0.eq_ignore_ascii_case(p))).unwrap();
        b.files.push((path.clone(), vec![]));
        let rel = rels_of(from);
        let l = text(&b.files, &rel).filter(|l| l.contains("</Relationships>")).unwrap_or(format!("{TOP}<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>"));
        let id = (1..).map(|n| format!("rId{n}")).find(|i| !l.contains(&format!("\"{i}\""))).unwrap();
        put(&mut b.files, &rel, l.replace("</Relationships>", &format!("<Relationship Id=\"{id}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}\" Target=\"/{path}\"/></Relationships>")));
        let t = text(&b.files, "[Content_Types].xml").unwrap_or_default();
        put(&mut b.files, "[Content_Types].xml", t.replace("</Types>", &format!("<Override PartName=\"/{path}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.{ct}+xml\"/></Types>")));
        (path, id)
    }
    fn settle(&mut self, s: usize) {
        let b = &mut self.books[self.sheets[s].book];
        let main = b.main.clone();
        (self.sheets[s].path, self.sheets[s].rid) = World::new_part(b, &main, "worksheets/sheet", "worksheet", "worksheet");
    }
    pub fn add_table(&mut self, s: usize, area: Area, cols: Vec<String>) {
        let sheet = &mut self.sheets[s];
        let b = &mut self.books[sheet.book];
        let (path, rid) = World::new_part(b, &sheet.path, "tables/table", "table", "table");
        let all: String = b.files.iter().filter(|f| f.0.contains("/tables/")).map(|f| String::from_utf8_lossy(&f.1).into_owned()).collect();
        let id = (1..).find(|n| !all.contains(&format!(" id=\"{n}\" name="))).unwrap();
        let name = (1..).map(|n| format!("Table{n}")).find(|n| !all.contains(&format!("\"{n}\""))).unwrap();
        let x = format!("{TOP}<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"{id}\" name=\"{name}\" displayName=\"{name}\" ref=\"{}\" totalsRowShown=\"0\"><autoFilter ref=\"{0}\"/><tableColumns/><tableStyleInfo name=\"TableStyleMedium2\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/></table>", area.name());
        put(&mut b.files, &path, x);
        sheet.tables.push(Table { name, area, cols, head: true, total: false, path, dirty: true });
        let old = sheet.part("tableParts").and_then(Node::parse).map_or(vec![], |n| n.kids);
        let list: String = old.iter().filter_map(|k| k.attrs.iter().find(|a| a.0.ends_with("id"))).map(|a| a.1.clone()).chain([rid]).map(|i| format!("<tablePart r:id=\"{i}\"/>")).collect();
        sheet.set_part("tableParts", format!("<tableParts count=\"{}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">{list}</tableParts>", old.len() + 1));
        self.version += 1;
    }
    /// Takes the table away; its cells stay.
    pub fn drop_table(&mut self, s: usize, t: usize) {
        let sheet = &mut self.sheets[s];
        let x = sheet.tables.remove(t);
        let b = &mut self.books[sheet.book];
        let rel = rels_of(&sheet.path);
        let id = rels(&b.files, &sheet.path).into_iter().find(|r| r.to.eq_ignore_ascii_case(&x.path)).map(|r| r.id).unwrap_or_default();
        let l = text(&b.files, &rel).unwrap_or_default();
        put(&mut b.files, &rel, cut(&l, "<Relationship ", |a| attr(a, "Id") == Some(&id)));
        b.files.retain(|f| f.0 != x.path);
        let t = text(&b.files, "[Content_Types].xml").unwrap_or_default();
        put(&mut b.files, "[Content_Types].xml", cut(&t, "<Override ", |a| attr(a, "PartName").is_some_and(|p| p.trim_start_matches('/').eq_ignore_ascii_case(&x.path))));
        let p = sheet.part("tableParts").unwrap_or("").to_string();
        let p = cut(&p, "<tablePart ", |a| a.contains(&format!("\"{id}\"")));
        let n = p.matches("<tablePart ").count();
        let p = p.replacen(&format!("count=\"{}\"", n + 1), &format!("count=\"{n}\""), 1);
        sheet.set_part("tableParts", if n == 0 { String::new() } else { p });
        self.version += 1;
    }
    pub fn rename_table(&mut self, s: usize, t: usize, new: &str) {
        let old = std::mem::replace(&mut self.sheets[s].tables[t].name, new.into());
        self.sheets[s].tables[t].dirty = true;
        self.each_formula(self.sheets[s].book, |x, _| if x.contains(&old) { x.replace(&format!("{old}["), &format!("{new}[")) } else { x.into() });
    }
    pub fn set_name(&mut self, b: usize, name: &str, text: String) {
        let b = &mut self.books[b];
        match b.names.iter_mut().find(|n| n.name.eq_ignore_ascii_case(name)) {
            Some(n) => n.text = text,
            None => b.names.push(Name { name: name.into(), sheet: None, text, rest: String::new() }),
        }
        b.dirty = true;
        self.version += 1;
    }
    pub fn set_array(&mut self, s: usize, a: Area, text: &str) {
        let f = Formula::kept(text, Some(a), 0);
        for r in a.r0..=a.r1 {
            for c in a.c0..=a.c1 {
                self.sheets[s].at(r, c).f = Some(f.clone());
            }
        }
        self.version += 1;
    }

    /// Changes the text of every formula and name of a book. `f` gets the sheet the formula stands on.
    pub fn each_formula(&mut self, book: usize, f: impl Fn(&str, usize) -> String) {
        for &s in &self.books[book].sheets {
            let sheet = &mut self.sheets[s];
            let mut hit = false;
            // All cells of an array formula share it.
            let mut arrays = HashMap::<*const Formula, (Rc<Formula>, Rc<Formula>)>::new();
            for c in sheet.rows.iter_mut().flatten() {
                if let Some(old) = &c.f {
                    if let Some((_, new)) = arrays.get(&Rc::as_ptr(old)) {
                        c.f = Some(new.clone());
                        continue;
                    }
                    let t = f(&old.text, s);
                    if t != *old.text {
                        let new = Rc::new(Formula {
                            text: t.into(),
                            array: old.array.clone(),
                            spill: old.spill,
                            fx: OnceCell::new(),
                            seen: Flag::new(0),
                        });
                        if old.array.get().is_some() {
                            arrays.insert(Rc::as_ptr(old), (old.clone(), new.clone()));
                        }
                        c.f = Some(new);
                        hit = true;
                    }
                }
            }
            sheet.dirty |= hit;
            for p in sheet.parts.iter_mut().filter(|p| matches!(&p.0[..], "conditionalFormatting" | "dataValidations") && p.1.contains("ormula")) {
                if let Some(mut n) = Node::parse(&p.1) {
                    fn walk(n: &mut Node, f: &dyn Fn(&str) -> String) {
                        if n.name.starts_with("formula") {
                            n.text = escape(&f(&unescape(&n.text)));
                        }
                        n.kids.iter_mut().for_each(|k| walk(k, f));
                    }
                    let old = n.clone();
                    walk(&mut n, &|t| f(t, s));
                    if n != old && !p.1.contains("xmlns") {
                        p.1.clear();
                        n.write(&mut p.1);
                        sheet.dirty = true;
                    }
                }
            }
        }
        let b = &mut self.books[book];
        for n in &mut b.names {
            let t = f(&n.text, n.sheet.unwrap_or(usize::MAX));
            if t != n.text {
                n.text = t;
                b.dirty = true;
            }
        }
        self.version += 1;
    }
    pub fn rename(&mut self, s: usize, new: &str) {
        if let Some(b) = self.before.as_mut().filter(|b| s < b.world.sheets.len()) {
            b.world.rename(s, new);
        }
        let (old, book) = (self.sheets[s].name.to_lowercase(), self.sheets[s].book);
        self.sheets[s].name = new.into();
        self.books[book].dirty = true;
        let pre = quoted(new) + "!";
        self.each_formula(book, |t, _| {
            if !t.contains('!') {
                return t.into();
            }
            map_refs(t, |r| {
                let hit = r.sheet().is_some_and(|n| n.to_lowercase() == old);
                Some(if hit { Ref { pre: &pre, ..*r }.text() } else { r.text() })
            })
        });
    }
    /// Puts cells in or takes them out, and moves everything that points behind them.
    pub fn insert(&mut self, s: usize, a: Area, down: bool, delete: bool) -> Result<(), &'static str> {
        self.shift(s, a, down, delete)?;
        if let Some(b) = &mut self.before {
            b.insert(s, a, down, delete);
        }
        Ok(())
    }
    fn shift(&mut self, s: usize, a: Area, down: bool, delete: bool) -> Result<(), &'static str> {
        let sheet = &mut self.sheets[s];
        sheet.dirty = true;
        if sheet.spills {
            // Results that fill several cells go back into their first one and come out again afterwards.
            for (r, c) in (0..sheet.rows.len())
                .flat_map(|r| (0..sheet.rows[r].len()).map(move |c| (r, c)))
                .collect::<Vec<_>>()
            {
                let x = &mut sheet.rows[r][c];
                let Some(f) = x.f.clone().filter(|f| f.spill) else {
                    continue;
                };
                if crate::calc::own(x, r as u32, c as u32).is_some() {
                    f.seen.set(0);
                } else {
                    (x.v, x.f) = (Val::Empty, None);
                }
            }
            for x in sheet
                .rows
                .iter()
                .flatten()
                .filter_map(|x| x.f.as_ref())
                .filter(|f| f.spill)
            {
                x.array.set(x.array.get().map(|a| Area::one(a.r0, a.c0)));
            }
        }
        let whole = if down { a.full_rows() } else { a.full_cols() };
        if !whole && sheet.merges.iter().any(|m| shifted(*m, &a, down, delete) == Some(*m) && m.meet(&if down { Area { r1: ROWS - 1, ..a } } else { Area { c1: COLS - 1, ..a } }).is_some()) {
            return Err("this would change part of a merged cell");
        }
        let (r0, r1, c0, c1) = (a.r0 as usize, a.r1 as usize, a.c0 as usize, a.c1 as usize);
        if down && whole {
            let n = r1 - r0 + 1;
            if delete {
                if r0 < sheet.rows.len() {
                    let end = (r1 + 1).min(sheet.rows.len());
                    sheet.rows.drain(r0..end);
                }
            } else if r0 < sheet.rows.len() {
                // New rows look like the one above.
                let like: Vec<Cell> = if r0 > 0 { sheet.rows[r0 - 1].iter().map(|c| Cell { style: c.style, ..BLANK }).collect() } else { vec![] };
                sheet.rows.splice(r0..r0, std::iter::repeat_n(like, n));
                if sheet.rows.len() > ROWS as usize {
                    return Err("rows would fall off the end of the sheet");
                }
            }
            sheet.info = std::mem::take(&mut sheet.info)
                .into_iter()
                .filter_map(|(r, i)| shifted(Area { r0: r, r1: r, c0: 0, c1: COLS - 1 }, &a, true, delete).map(|x| (x.r0, i)))
                .collect();
        } else if down {
            for c in c0..=c1.min(sheet.rows.iter().map(|r| r.len()).max().unwrap_or(0).max(1) - 1) {
                let n = r1 - r0 + 1;
                let last = sheet.rows.len();
                if delete {
                    for r in r0..last {
                        let v = if r + n < last { sheet.cell((r + n) as u32, c as u32).clone() } else { BLANK };
                        if c < sheet.rows[r].len() || v.style != 0 || v.f.is_some() || !matches!(v.v, Val::Empty) {
                            *sheet.at(r as u32, c as u32) = v;
                        }
                    }
                } else if r0 < last {
                    for r in (r0..last).rev() {
                        let v = sheet.cell(r as u32, c as u32).clone();
                        if (r + n) < ROWS as usize {
                            *sheet.at((r + n) as u32, c as u32) = v;
                        }
                    }
                    let style = if r0 > 0 { sheet.cell(r0 as u32 - 1, c as u32).style } else { 0 };
                    (r0..=r1).for_each(|r| *sheet.at(r as u32, c as u32) = Cell { style, ..BLANK });
                }
            }
        } else {
            let last = r1.min(sheet.rows.len().max(1) - 1);
            for row in sheet.rows.iter_mut().take(last + 1).skip(r0) {
                if c0 >= row.len() {
                    continue;
                }
                if delete {
                    let end = (c1 + 1).min(row.len());
                    row.drain(c0..end);
                } else {
                    let style = if c0 > 0 { row[c0 - 1].style } else { 0 };
                    row.splice(c0..c0, std::iter::repeat_n(Cell { style, ..BLANK }, c1 - c0 + 1));
                    row.truncate(COLS as usize);
                }
            }
            if whole {
                let like = if c0 > 0 { sheet.col(a.c0 - 1).cloned() } else { None };
                sheet.cols = std::mem::take(&mut sheet.cols)
                    .into_iter()
                    .filter_map(|c| {
                        // The rows of the block do not matter here.
                        let x = shifted(Area { r0: 0, r1: 0, c0: c.from, c1: c.to }, &a, false, delete)?;
                        Some(Col { from: x.c0, to: x.c1, ..c })
                    })
                    .collect();
                if let (false, Some(l)) = (delete, like) {
                    sheet.split_cols(a.c0, a.c1, |c| (c.width, c.style, c.hidden) = (l.width, l.style, false));
                }
            }
        }
        let go = |x: Area| shifted(x, &a, down, delete);
        sheet.merges = sheet.merges.iter().filter_map(|m| go(*m)).filter(|m| m.size() > 1).collect();
        for t in &mut sheet.tables {
            let new = go(t.area).unwrap_or(t.area);
            t.dirty |= new != t.area;
            if new.cols() < t.area.cols() {
                let gone = (t.area.cols() - new.cols()) as usize;
                let from = a.c0.saturating_sub(t.area.c0) as usize;
                t.cols.drain(from..(from + gone).min(t.cols.len()));
            } else if new.cols() > t.area.cols() {
                let from = (a.c0 - t.area.c0) as usize;
                for i in 0..(new.cols() - t.area.cols()) as usize {
                    let n = (1..).map(|n| format!("Column{n}")).find(|n| !t.cols.contains(n)).unwrap();
                    t.cols.insert(from + i, n);
                }
            }
            t.area = new;
        }
        // Blocks named in the other parts: filters, rules, links.
        for (n, x) in &mut sheet.parts {
            if !matches!(&n[..], "autoFilter" | "conditionalFormatting" | "dataValidations" | "hyperlinks" | "sortState" | "ignoredErrors" | "protectedRanges") {
                continue;
            }
            let Some(mut node) = Node::parse(x) else { continue };
            fn walk(n: &mut Node, go: &dyn Fn(Area) -> Option<Area>) -> bool {
                for (k, v) in &mut n.attrs {
                    if k == "ref" || k == "sqref" {
                        let l: Vec<String> = v.split(' ').filter_map(|p| Area::parse(p).map_or(Some(p.to_string()), |a| go(a).map(|a| a.name()))).collect();
                        if l.is_empty() {
                            return false;
                        }
                        *v = l.join(" ");
                    }
                }
                n.kids.retain_mut(|k| walk(k, go));
                true
            }
            let old = node.clone();
            let keep = walk(&mut node, &go);
            if !keep || node.kids.is_empty() && !old.kids.is_empty() {
                x.clear();
            } else if node != old {
                // Names with a prefix lose it when they are read: put the text back only if there are none.
                if !x.contains("xr:") && !x.contains("x14") && !x.contains("r:id") {
                    x.clear();
                    node.write(x);
                } else {
                    let mut y = x.clone();
                    for (o, n) in blocks(&old).iter().zip(blocks(&node)) {
                        y = y.replace(&format!("ref=\"{o}\""), &format!("ref=\"\u{1}{n}\""));
                    }
                    *x = y.replace('\u{1}', "");
                }
            }
        }
        sheet.parts.retain(|p| !p.1.is_empty());
        let (book, name) = (self.sheets[s].book, self.sheets[s].name.to_lowercase());
        self.each_formula(book, |t, on| {
            map_refs(t, |r| {
                let hit = match r.sheet() { Some(n) => n.to_lowercase() == name, None => on == s };
                if hit {
                    r.area = go(r.area)?;
                }
                Some(r.text())
            })
        });
        // Array formulas know where they stand. The first cell of each comes first.
        let mut arrays = HashMap::<*const Formula, (Rc<Formula>, Rc<Formula>)>::new();
        for r in 0..self.sheets[s].rows.len() {
            for c in 0..self.sheets[s].rows[r].len() {
                let x = &mut self.sheets[s].rows[r][c];
                if let Some(f) = &x.f
                    && let Some(was) = f.array.get()
                {
                    let (r, c) = (r as u32, c as u32);
                    let new = arrays.entry(Rc::as_ptr(f)).or_insert_with(|| {
                        let b = Area {
                            r0: r,
                            c0: c,
                            r1: r + was.rows() - 1,
                            c1: c + was.cols() - 1,
                        };
                        (
                            f.clone(),
                            if b == was {
                                f.clone()
                            } else {
                                Rc::new(Formula {
                                    text: f.text.clone(),
                                    array: Flag::new(Some(b)),
                                    spill: f.spill,
                                    fx: OnceCell::new(),
                                    seen: Flag::new(0),
                                })
                            },
                        )
                    });
                    x.f = Some(new.1.clone());
                }
            }
        }
        Ok(())
    }

    /// The file. `macros` false leaves them out, for .xlsx.
    pub fn save(&self, book: usize, macros: bool) -> Vec<u8> {
        let b = &self.books[book];
        let mut files = b.files.clone();
        let index: HashMap<*const u8, usize> = b.strings.iter().enumerate().map(|(i, s)| (s.0.as_ptr(), i)).collect();
        let mut extra = Strings { first: b.strings.len(), new: vec![], known: b.strings.iter().enumerate().filter(|s| !s.1.1.contains("<r>")).map(|(i, s)| (s.0.clone(), i)).collect() };
        let mut types = text(&files, "[Content_Types].xml").unwrap_or_default();
        let rel_path = rels_of(&b.main);
        let mut links = text(&files, &rel_path).unwrap_or_default();
        const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const CT: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
        let dir = b.main.rsplit_once('/').map_or(String::new(), |d| format!("{}/", d.0));
        let add = |types: &mut String, links: &mut String, path: &str, kind: &str, ct: &str| -> String {
            let id = (1..).map(|n| format!("rId{n}")).find(|i| !links.contains(&format!("\"{i}\""))).unwrap();
            *links = links.replace("</Relationships>", &format!("<Relationship Id=\"{id}\" Type=\"{REL}/{kind}\" Target=\"/{path}\"/></Relationships>"));
            *types = types.replace("</Types>", &format!("<Override PartName=\"/{path}\" ContentType=\"{ct}\"/></Types>"));
            id
        };
        let gone = |files: &mut Vec<(String, Vec<u8>)>, types: &mut String, links: &mut String, path: &str| {
            files.retain(|f| !f.0.eq_ignore_ascii_case(path) && !f.0.eq_ignore_ascii_case(&rels_of(path)));
            *types = cut(types, "<Override ", |a| attr(a, "PartName").is_some_and(|p| p.trim_start_matches('/').eq_ignore_ascii_case(path)));
            *links = cut(links, "<Relationship ", |a| attr(a, "Target").is_some_and(|t| join(&b.main, t).eq_ignore_ascii_case(path)));
        };
        // Formulas that fill as many cells as they need are marked, and another part says what the mark means.
        let mut cm = b
            .sheets
            .iter()
            .map(|s| self.sheets[*s].cm)
            .max()
            .unwrap_or(0);
        let path = format!("{dir}metadata.xml");
        if cm == 0
            && b.sheets.iter().any(|s| self.sheets[*s].spills)
            && !files.iter().any(|f| f.0.eq_ignore_ascii_case(&path))
        {
            cm = 1;
            add(
                &mut types,
                &mut links,
                &path,
                "sheetMetadata",
                &format!("{CT}.sheetMetadata+xml"),
            );
            put(&mut files, &path, format!("{TOP}{METADATA}"));
        }
        let mut list = String::new();
        for (i, &s) in b.sheets.iter().enumerate() {
            let sheet = &self.sheets[s];
            let (mut path, mut rid) = (sheet.path.clone(), sheet.rid.clone());
            if path.is_empty() {
                path = (1..).map(|n| format!("{dir}worksheets/sheet{n}.xml")).find(|p| !files.iter().any(|f| f.0.eq_ignore_ascii_case(p))).unwrap();
                rid = add(&mut types, &mut links, &path, "worksheet", &format!("{CT}.worksheet+xml"));
            }
            if sheet.dirty {
                put(&mut files, &path, sheet.xml(&index, &mut extra, cm));
            }
            for t in sheet.tables.iter().filter(|t| t.dirty) {
                if let Some(x) = text(&files, &t.path).and_then(|x| write_table(&x, t)) {
                    put(&mut files, &t.path, x);
                }
            }
            let state = ["", " state=\"hidden\"", " state=\"veryHidden\""][sheet.hidden as usize];
            list += &format!("<sheet name=\"{}\" sheetId=\"{}\"{state} r:id=\"{rid}\"/>", escape(&sheet.name), if sheet.id == 0 { i as u32 + 1 } else { sheet.id });
        }
        for s in self.sheets.iter().filter(|s| s.book == book && s.gone && !s.path.is_empty()) {
            gone(&mut files, &mut types, &mut links, &s.path);
        }
        if !extra.new.is_empty() {
            let path = rels(&files, &b.main).into_iter().find(|r| r.kind == "sharedStrings").map(|r| r.to);
            let path = path.unwrap_or_else(|| {
                let p = format!("{dir}sharedStrings.xml");
                add(&mut types, &mut links, &p, "sharedStrings", &format!("{CT}.sharedStrings+xml"));
                p
            });
            let mut x = format!("{TOP}<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" uniqueCount=\"{}\">", extra.first + extra.new.len());
            b.strings.iter().for_each(|s| x += &s.1);
            extra.new.iter().for_each(|s| x += &format!("<si><t xml:space=\"preserve\">{}</t></si>", escape(s)));
            put(&mut files, &path, x + "</sst>");
        }
        if b.styles.dirty {
            let path = rels(&files, &b.main).into_iter().find(|r| r.kind == "styles").map(|r| r.to);
            let path = path.unwrap_or_else(|| {
                let p = format!("{dir}styles.xml");
                add(&mut types, &mut links, &p, "styles", &format!("{CT}.styles+xml"));
                p
            });
            put(&mut files, &path, b.styles.xml());
        }
        let any = b.dirty || b.sheets.iter().any(|s| self.sheets[*s].dirty);
        if any {
            // Excel makes its own order of calculation anew.
            for r in rels(&files, &b.main).iter().filter(|r| r.kind == "calcChain") {
                gone(&mut files, &mut types, &mut links, &r.to);
            }
        }
        if !macros {
            for r in rels(&files, &b.main).iter().filter(|r| r.kind == "vbaProject") {
                gone(&mut files, &mut types, &mut links, &r.to);
            }
            types = types.replace("application/vnd.ms-excel.sheet.macroEnabled.main+xml", &format!("{CT}.sheet.main+xml"));
        }
        if any || !macros {
            put(&mut files, "[Content_Types].xml", types);
            put(&mut files, &rel_path, links);
            let mut x = text(&files, &b.main).unwrap_or_default();
            // The prefix that the file has for r: may be another one.
            if !x.contains("xmlns:r=") {
                x = x.replacen("<workbook ", &format!("<workbook xmlns:r=\"{REL}\" "), 1);
            }
            x = swap_part(&x, "sheets", &format!("<sheets>{list}</sheets>"), &["definedNames", "calcPr"]);
            let names: String = b
                .names
                .iter()
                .filter(|n| n.sheet.is_none_or(|s| !self.sheets[s].gone))
                .map(|n| {
                    let local = n
                        .sheet
                        .and_then(|s| b.sheets.iter().position(|x| *x == s))
                        .map_or(String::new(), |i| format!(" localSheetId=\"{i}\""));
                    format!(
                        "<definedName name=\"{}\"{local}{}>{}</definedName>",
                        escape(&n.name),
                        n.rest,
                        escape(&crate::prefix::stored(&n.text, true))
                    )
                })
                .collect();
            x = swap_part(&x, "definedNames", &if names.is_empty() { names } else { format!("<definedNames>{names}</definedNames>") }, &["calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "extLst"]);
            x = swap_part(&x, "calcPr", "<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/>", &["oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "webPublishing", "fileRecoveryPr", "extLst"]);
            let tab = b.sheets.iter().position(|s| *s == b.active).unwrap_or(0);
            if let Some(i) = x.find("<workbookView ") {
                let end = i + x[i..].find('>').unwrap_or(0);
                let old = &x[i + 14..end];
                let keep: String = attrs(old).filter(|a| !matches!(a.0, "activeTab" | "firstSheet")).map(|(k, v)| format!(" {k}=\"{v}\"")).collect();
                x = format!("{}<workbookView{keep} activeTab=\"{tab}\"/{}", &x[..i], &x[end..]);
            }
            put(&mut files, &b.main, x);
        }
        crate::zip::write(&files)
    }
    /// Puts macros into a book.
    pub fn set_modules(&mut self, book: usize, mods: Vec<Module>) {
        let b = &mut self.books[book];
        b.files.retain(|f| !f.0.eq_ignore_ascii_case("xl/vbaProject.bin"));
        b.files.push(("xl/vbaProject.bin".into(), crate::ole::project(&mods)));
        let t = text(&b.files, "[Content_Types].xml").unwrap_or_default().replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
        let mut p = rels_of(&b.main);
        let l = text(&b.files, &p).unwrap_or_default();
        if !l.contains("vbaProject") {
            put(&mut b.files, "[Content_Types].xml", t.replace("</Types>", "<Override PartName=\"/xl/vbaProject.bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>"));
            put(&mut b.files, &std::mem::take(&mut p), l.replace("</Relationships>", "<Relationship Id=\"rIdVba\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"/xl/vbaProject.bin\"/></Relationships>"));
        }
        b.mods = mods;
    }
}
fn blocks(n: &Node) -> Vec<String> {
    let mut o: Vec<String> = n.attrs.iter().filter(|a| a.0 == "ref" || a.0 == "sqref").map(|a| a.1.clone()).collect();
    n.kids.iter().for_each(|k| o.extend(blocks(k)));
    o
}
/// Takes out single elements whose attributes fit.
fn cut(x: &str, tag: &str, hit: impl Fn(&str) -> bool) -> String {
    let (mut o, mut r) = (String::with_capacity(x.len()), x);
    while let Some(i) = r.find(tag) {
        let end = i + r[i..].find('>').map_or(r.len() - i, |n| n + 1);
        o += &r[..i];
        if !hit(r[i + tag.len()..end].trim_end_matches(['/', '>'])) {
            o += &r[i..end];
        }
        r = &r[end..];
    }
    o + r
}
/// Swaps a child of the root for another text, or puts it before the first of `before`.
fn swap_part(x: &str, name: &str, new: &str, before: &[&str]) -> String {
    let find = |n: &str| [' ', '>', '/'].iter().filter_map(|c| x.find(&format!("<{n}{c}"))).min();
    if let Some(i) = find(name) {
        let mut e = crate::xml::Xml { s: x, at: i };
        if let Some(Ev::Open(_, _, false)) = e.next() {
            e.skip_element();
        }
        return format!("{}{new}{}", &x[..i], &x[e.at..]);
    }
    let i = before.iter().filter_map(|b| find(b)).min().or(x.rfind("</workbook>")).unwrap_or(x.len());
    format!("{}{new}{}", &x[..i], &x[i..])
}
/// 'My sheet' or Sheet1, as a formula needs it.
pub fn quoted(n: &str) -> String {
    let plain = n.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.') && !n.starts_with(|c: char| c.is_ascii_digit()) && lex_ref(n).is_none();
    if plain { n.into() } else { format!("'{}'", n.replace('\'', "''")) }
}
fn table(x: &str, path: &str) -> Option<Table> {
    let n = Node::parse(x)?;
    let cols = n.kid("tableColumns")?.kids.iter().map(|c| unescape(c.get("name").unwrap_or("")).replace("_x000a_", "\n")).collect();
    Some(Table { name: unescape(n.get("displayName").or(n.get("name"))?), area: Area::parse(n.get("ref")?)?, cols, head: n.get("headerRowCount") != Some("0"), total: n.get("totalsRowCount").is_some_and(|c| c != "0"), path: path.into(), dirty: false })
}
fn write_table(x: &str, t: &Table) -> Option<String> {
    let mut n = Node::parse(x)?;
    n.set("ref", Some(&t.area.name()));
    if let Some(f) = n.kids.iter_mut().find(|k| k.name == "autoFilter") {
        f.set("ref", Some(&Area { r1: t.area.r1 - t.total as u32, ..t.area }.name()));
    }
    let k = n.kids.iter_mut().find(|k| k.name == "tableColumns")?;
    let mut id = k.kids.iter().filter_map(|c| c.get("id")?.parse::<u32>().ok()).max().unwrap_or(0);
    let old = std::mem::take(&mut k.kids);
    for c in &t.cols {
        let c = escape(c);
        k.kids.push(old.iter().find(|o| o.get("name") == Some(&c)).cloned().unwrap_or_else(|| {
            id += 1;
            Node::new("tableColumn", &[("id", &id.to_string()), ("name", &c)])
        }));
    }
    k.set("count", Some(&t.cols.len().to_string()));
    let mut o = String::from(TOP);
    n.write(&mut o);
    Some(o)
}
/// A number as a cell shows it without a format.
pub fn general(n: f64) -> String {
    number(n, 15)
}
