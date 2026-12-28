//! Formulas: reads them, works them out when their value is asked for, and has the worksheet functions.

use crate::book::{Area, COLS, Formula, ROWS, World, lex_ref};
use crate::format::{self, serial, ymd};
use crate::more;
use crate::names::F;
use crate::run::Vm;
use crate::value::{Val, like, parse as read_num};
use std::cmp::{Ordering, Reverse};
use std::collections::HashMap;
use std::rc::Rc;

pub const NULL: i32 = 2000;
pub const DIV0: i32 = 2007;
pub const VALUE: i32 = 2015;
pub const REF: i32 = 2023;
pub const NAME: i32 = 2029;
pub const NUM: i32 = 2036;
pub const NA: i32 = 2042;
/// Not values of a cell: a chain that is too long to follow at once, and a function that is not known.
const DEEP: i32 = -1;
pub const UNKNOWN: i32 = -2;
const SPILL: i32 = 2045;
pub type R<T> = Result<T, i32>;

pub fn err_text(n: i32) -> &'static str {
    match n {
        NULL => "#NULL!",
        DIV0 => "#DIV/0!",
        REF => "#REF!",
        NAME => "#NAME?",
        NUM => "#NUM!",
        NA => "#N/A",
        2043 => "#GETTING_DATA",
        2045 => "#SPILL!",
        2050 => "#CALC!",
        _ => "#VALUE!",
    }
}
pub fn err_code(s: &str) -> i32 {
    [NULL, DIV0, REF, NAME, NUM, NA, 2043, 2045, 2050]
        .into_iter()
        .find(|n| err_text(*n) == s)
        .unwrap_or(VALUE)
}

#[derive(Debug)]
pub struct Grid {
    pub rows: usize,
    pub cols: usize,
    /// Row by row.
    pub v: Vec<Val>,
}
#[derive(Debug)]
pub enum Fx {
    Lit(Val),
    Ref(usize, Area),
    Name(Rc<str>),
    Table(Rc<str>, Option<(Rc<str>, Rc<str>)>, char),
    Bin(char, Box<(Fx, Fx)>),
    Neg(Box<Fx>),
    Pct(Box<Fx>),
    Span(Box<(Fx, Fx)>),
    Union(Vec<Fx>),
    Grid(Rc<Grid>),
    Call(F, Rc<str>, Vec<Fx>),
    /// LAMBDA: its names, and whether each may be left out, and what it works out.
    Made(Rc<Made>),
    /// A function made in the formula and the arguments for it.
    Run(Box<Fx>, Vec<Fx>),
    /// What two blocks have in common.
    Meet(Box<(Fx, Fx)>),
    Missing,
}
pub type Made = (Vec<(Rc<str>, bool)>, Fx);
/// A function as a value.
#[derive(Debug)]
pub enum Lam {
    Made(Rc<Made>, Vec<(Rc<str>, X)>),
    Own(F),
}
impl Fx {
    /// Can it give more than one value where blocks count cell by cell?
    pub fn wide(&self) -> bool {
        match self {
            Fx::Lit(_) | Fx::Missing => false,
            Fx::Ref(_, a) => a.size() > 1,
            Fx::Bin(_, b) => b.0.wide() || b.1.wide(),
            Fx::Neg(x) | Fx::Pct(x) => x.wide(),
            Fx::Call(F::single, ..) => false,
            // These make one value out of a block.
            Fx::Call(
                F::sum
                | F::average
                | F::count
                | F::counta
                | F::countblank
                | F::min
                | F::max
                | F::product
                | F::median
                | F::sumproduct
                | F::subtotal
                | F::and
                | F::or
                | F::stdev
                | F::var
                | F::textjoin
                | F::concat
                | F::rows
                | F::columns,
                _,
                l,
            ) => l.iter().any(|x| {
                !matches!(x, Fx::Ref(..) | Fx::Name(_) | Fx::Table(..) | Fx::Span(_)) && x.wide()
            }),
            Fx::Call(f, _, l)
                if more::each_cell(*f)
                    || matches!(
                        f,
                        F::if_
                            | F::iferror
                            | F::round
                            | F::abs
                            | F::len
                            | F::left
                            | F::right
                            | F::mid
                            | F::text
                            | F::date
                            | F::year
                            | F::month
                            | F::day
                            | F::today
                            | F::now
                            | F::not
                            | F::isblank
                            | F::isnumber
                            | F::upper
                            | F::lower
                            | F::trim
                    ) =>
            {
                l.iter().any(Fx::wide)
            }
            _ => true,
        }
    }
}
/// What a part of a formula gives.
#[derive(Clone, Debug)]
pub enum X {
    V(Val),
    R(usize, Area),
    U(Rc<Vec<(usize, Area)>>),
    A(Rc<Grid>),
    L(Rc<Lam>),
}
use X::*;

#[derive(Clone)]
pub struct At {
    pub book: usize,
    pub sheet: usize,
    pub r: u32,
    pub c: u32,
    /// Blocks count cell by cell, as in array formulas.
    pub arr: bool,
    pub deep: u32,
    pub lets: Vec<(Rc<str>, X)>,
    /// How many functions made in formulas are at work inside each other.
    pub calls: u32,
}

struct P<'a> {
    s: &'a str,
    i: usize,
    w: &'a World,
    book: usize,
    sheet: usize,
}
/// None: something in it is not understood.
pub fn parse(s: &str, w: &World, book: usize, sheet: usize) -> Option<Fx> {
    let mut p = P {
        s: s.trim(),
        i: 0,
        w,
        book,
        sheet,
    };
    let e = p.level(0)?;
    p.blank();
    (p.i == p.s.len()).then_some(e)
}
impl P<'_> {
    fn rest(&self) -> &str {
        &self.s[self.i..]
    }
    fn blank(&mut self) {
        self.i += self.rest().len() - self.rest().trim_start().len();
    }
    fn eat(&mut self, t: &str) -> bool {
        self.blank();
        let y = self.rest().starts_with(t);
        if y {
            self.i += t.len();
        }
        y
    }
    fn level(&mut self, l: usize) -> Option<Fx> {
        const OPS: [&[(&str, char)]; 5] = [
            &[
                ("<=", 'l'),
                (">=", 'g'),
                ("<>", 'n'),
                ("=", '='),
                ("<", '<'),
                (">", '>'),
            ],
            &[("&", '&')],
            &[("+", '+'), ("-", '-')],
            &[("*", '*'), ("/", '/')],
            &[("^", '^')],
        ];
        if l == 5 {
            if self.eat("-") {
                return Some(Fx::Neg(Box::new(self.level(5)?)));
            }
            if self.eat("+") {
                return self.level(5);
            }
            if self.eat("@") {
                return Some(Fx::Call(F::single, "single".into(), vec![self.level(5)?]));
            }
            let mut a = self.atom()?;
            loop {
                if self.eat("%") {
                    a = Fx::Pct(Box::new(a));
                } else if self.eat(":") {
                    a = Fx::Span(Box::new((a, self.atom()?)));
                } else if self.rest().starts_with('(')
                    && matches!(a, Fx::Made(_) | Fx::Call(..) | Fx::Run(..))
                {
                    self.i += 1;
                    a = Fx::Run(Box::new(a), self.args()?);
                } else if self.rest().starts_with('#')
                    && !self.rest()[1..].starts_with(char::is_alphabetic)
                {
                    self.i += 1;
                    a = Fx::Call(F::anchorarray, "anchorarray".into(), vec![a]);
                } else if self.s[..self.i].ends_with(' ')
                    && matches!(a, Fx::Ref(..) | Fx::Name(_) | Fx::Table(..))
                    && self
                        .rest()
                        .starts_with(|c: char| c.is_alphabetic() || c == '$')
                {
                    self.blank();
                    a = Fx::Meet(Box::new((a, self.level(5)?)));
                } else {
                    return Some(a);
                }
            }
        }
        let mut a = self.level(l + 1)?;
        loop {
            let Some(op) = OPS[l].iter().find(|o| self.eat(o.0)) else {
                return Some(a);
            };
            a = Fx::Bin(op.1, Box::new((a, self.level(l + 1)?)));
        }
    }
    fn args(&mut self) -> Option<Vec<Fx>> {
        let mut o = vec![];
        if self.eat(")") {
            return Some(o);
        }
        loop {
            self.blank();
            o.push(if self.rest().starts_with([',', ')']) {
                Fx::Missing
            } else {
                self.level(0)?
            });
            if self.eat(")") {
                return Some(o);
            }
            if !self.eat(",") || o.len() > 255 {
                return None;
            }
        }
    }
    fn lit(&mut self) -> Option<Val> {
        self.blank();
        let r = self.rest();
        let c = *r.as_bytes().first()?;
        if c == b'"' {
            let (mut t, mut at) = (String::new(), 1);
            loop {
                let n = r[at..].find('"')?;
                t += &r[at..at + n];
                at += n + 1;
                if !r[at..].starts_with('"') {
                    break;
                }
                t.push('"');
                at += 1;
            }
            self.i += at;
            return Some(t.into());
        }
        if c == b'#' {
            let e = [NULL, DIV0, VALUE, REF, NAME, NUM, NA]
                .into_iter()
                .find(|n| r.starts_with(err_text(*n)))?;
            // #REF!A1 pointed at a sheet that is gone.
            if e == REF
                && let Some((_, n)) = crate::book::lex_ref(&r[5..])
            {
                self.i += n;
            }
            self.i += err_text(e).len();
            return Some(Val::Err(e));
        }
        if c.is_ascii_digit() || c == b'.' {
            let b = r.as_bytes();
            let mut n = b
                .iter()
                .take_while(|c| c.is_ascii_digit() || **c == b'.')
                .count();
            if matches!(b.get(n), Some(b'e' | b'E')) {
                let sign = matches!(b.get(n + 1), Some(b'+' | b'-')) as usize;
                let d = b[n + 1 + sign..]
                    .iter()
                    .take_while(|c| c.is_ascii_digit())
                    .count();
                if d > 0 {
                    n += 1 + sign + d;
                }
            }
            let v = r[..n].parse().ok()?;
            self.i += n;
            return Some(Val::Double(v));
        }
        for (t, v) in [("TRUE", true), ("FALSE", false)] {
            if r.get(..t.len()).is_some_and(|x| x.eq_ignore_ascii_case(t))
                && !r[t.len()..].starts_with(|c: char| {
                    c.is_alphanumeric() || matches!(c, '_' | '.' | '(' | '!')
                })
            {
                self.i += t.len();
                return Some(Val::Bool(v));
            }
        }
        None
    }
    fn atom(&mut self) -> Option<Fx> {
        self.blank();
        // 1:3 is a reference, 1 is a number.
        if let Some((r, n)) = lex_ref(self.rest()) {
            let s = match r.sheet() {
                Some(n) => self.w.find_sheet(self.book, &n),
                None => Some(self.sheet),
            };
            let area = r.area;
            self.i += n;
            return Some(s.map_or(Fx::Lit(Val::Err(REF)), |s| Fx::Ref(s, area)));
        }
        if let Some(v) = self.lit() {
            return Some(Fx::Lit(v));
        }
        if self.eat("(") {
            let e = self.level(0)?;
            if self.eat(",") {
                let mut l = vec![e, self.level(0)?];
                while self.eat(",") {
                    l.push(self.level(0)?);
                }
                return self.eat(")").then_some(Fx::Union(l));
            }
            return self.eat(")").then_some(e);
        }
        if self.eat("{") {
            let (mut v, mut rows, mut n) = (vec![], 1, 0);
            loop {
                let neg = self.eat("-");
                let x = self.lit()?;
                v.push(if neg { Val::Double(-x.num().ok()?) } else { x });
                n += 1;
                if self.eat(";") {
                    rows += 1;
                } else if self.eat("}") {
                    return (n % rows == 0).then(|| {
                        Fx::Grid(Rc::new(Grid {
                            rows,
                            cols: n / rows,
                            v,
                        }))
                    });
                } else if !self.eat(",") {
                    return None;
                }
            }
        }
        // Sheet1!Name
        let r = self.rest();
        let n = r
            .find(|c: char| !(c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?')))
            .unwrap_or(r.len());
        if n == 0 {
            // [@Col] in the table itself
            return if r.starts_with('[') {
                self.table("".into())
            } else {
                None
            };
        }
        let name = r[..n].to_lowercase();
        self.i += n;
        if self.rest().starts_with('!') {
            self.i += 1;
            return self.atom();
        }
        if self.rest().starts_with('(') {
            self.i += 1;
            let name = name
                .trim_start_matches("_xlfn.")
                .trim_start_matches("_xlws.");
            let args = self.args()?;
            let f = F::lookup_name(&name.replace('.', "_"));
            if f == F::lambda {
                let mut args = args;
                let body = args.pop()?;
                let names = args
                    .iter()
                    .map(|a| match a {
                        Fx::Name(n) => Some((n.clone(), false)),
                        Fx::Table(t, Some((n, _)), _) if t.is_empty() => Some((n.clone(), true)),
                        _ => None,
                    })
                    .collect::<Option<_>>()?;
                return Some(Fx::Made(Rc::new((names, body))));
            }
            return Some(Fx::Call(f, name.trim_start_matches("_xlpm.").into(), args));
        }
        if self.rest().starts_with('[') {
            return self.table(name.into());
        }
        Some(Fx::Name(
            ["_xlpm.", "_xlop.", "_xleta."]
                .iter()
                .fold(&name[..], |n, p| n.trim_start_matches(p))
                .into(),
        ))
    }
    /// Table[Column], Table[@Column], Table[[#This Row],[Column]], Table[[#Headers],[A]:[B]]
    fn table(&mut self, name: Rc<str>) -> Option<Fx> {
        let r = self.rest();
        let (mut deep, mut end) = (0, 0);
        for (i, c) in r.char_indices() {
            deep += (c == '[') as i32 - (c == ']') as i32;
            if deep == 0 {
                end = i;
                break;
            }
        }
        let body = r.get(1..end)?.trim().to_string();
        self.i += end + 1;
        let (mut part, mut cols) = ('d', vec![]);
        let mut body = &body[..];
        if let Some(b) = body.strip_prefix('@') {
            (part, body) = ('@', b);
        }
        let mut spec = |s: &str| match &s.to_lowercase()[..] {
            "#all" => part = 'a',
            "#data" => part = 'd',
            "#headers" => part = 'h',
            "#totals" => part = 't',
            "#this row" => part = '@',
            c => cols.push(Rc::from(c.replace('\'', ""))),
        };
        if body.starts_with('[') {
            body.split(['[', ']'])
                .map(str::trim)
                .filter(|s| !matches!(*s, "" | "," | ":"))
                .for_each(&mut spec);
        } else if !body.is_empty() {
            spec(body);
        }
        let c = cols
            .first()
            .cloned()
            .map(|a: Rc<str>| (a.clone(), cols.get(1).cloned().unwrap_or(a)));
        Some(Fx::Table(name, c, part))
    }
}

/// Compares as a sheet does: numbers, then text, then FALSE and TRUE.
pub fn compare(a: &Val, b: &Val) -> Ordering {
    let kind = |v: &Val| match v {
        Val::Str(_) => 1,
        Val::Bool(_) => 2,
        Val::Err(_) => 3,
        Val::Empty => 0,
        _ => 0,
    };
    match (a, b) {
        (Val::Empty, Val::Str(s)) => {
            if s.is_empty() {
                Ordering::Equal
            } else {
                Ordering::Less
            }
        }
        (Val::Str(s), Val::Empty) => {
            if s.is_empty() {
                Ordering::Equal
            } else {
                Ordering::Greater
            }
        }
        (Val::Empty, Val::Bool(b)) => false.cmp(b),
        (Val::Bool(a), Val::Empty) => a.cmp(&false),
        (Val::Str(a), Val::Str(b)) => {
            if a.is_ascii() && b.is_ascii() {
                a.bytes()
                    .map(|c| c.to_ascii_lowercase())
                    .cmp(b.bytes().map(|c| c.to_ascii_lowercase()))
            } else {
                a.to_lowercase().cmp(&b.to_lowercase())
            }
        }
        (Val::Bool(a), Val::Bool(b)) => a.cmp(b),
        _ if kind(a) != kind(b) => kind(a).cmp(&kind(b)),
        (Val::Err(a), Val::Err(b)) => a.cmp(b),
        _ => {
            let (x, y) = (a.num().unwrap_or(0.0), b.num().unwrap_or(0.0));
            // Only 15 digits count.
            if (x - y).abs() <= x.abs() * 4e-15 {
                Ordering::Equal
            } else {
                x.total_cmp(&y)
            }
        }
    }
}
/// A value as a number in a formula.
pub fn num(v: &Val) -> R<f64> {
    match v {
        Val::Double(n) => Ok(*n),
        Val::Bool(b) => Ok(*b as u8 as f64),
        Val::Err(e) => Err(*e),
        Val::Empty | Val::Missing => Ok(0.0),
        Val::Str(s) => {
            let t = s.trim();
            t.strip_suffix('%')
                .and_then(read_num)
                .map(|n| n / 100.0)
                .or_else(|| {
                    if t.starts_with('&') {
                        None
                    } else {
                        read_num(t)
                    }
                })
                .or_else(|| format::read_date(t))
                .ok_or(VALUE)
        }
        v => v.num().or(Err(VALUE)),
    }
}
pub fn text(v: &Val) -> R<Rc<str>> {
    match v {
        Val::Str(s) => Ok(s.clone()),
        Val::Bool(b) => Ok(if *b { "TRUE" } else { "FALSE" }.into()),
        Val::Err(e) => Err(*e),
        Val::Date(n) => Ok(crate::value::number(*n, 15).into()),
        Val::Missing => Ok("".into()),
        v => v.text().or(Err(VALUE)),
    }
}
pub fn truth(v: &Val) -> R<bool> {
    match v {
        Val::Str(s) if s.eq_ignore_ascii_case("true") => Ok(true),
        Val::Str(s) if s.eq_ignore_ascii_case("false") => Ok(false),
        Val::Str(_) => Err(VALUE),
        v => Ok(num(v)? != 0.0),
    }
}
/// Numbers in a block: text and TRUE do not count there.
pub fn plain(v: &Val) -> Option<f64> {
    match v {
        Val::Double(n) | Val::Date(n) => Some(*n),
        Val::Int(_)
        | Val::Long(_)
        | Val::Single(_)
        | Val::Money(_)
        | Val::Byte(_)
        | Val::Big(_) => v.num().ok(),
        _ => None,
    }
}
pub fn fine(n: f64) -> R<Val> {
    if n.is_finite() {
        Ok(Val::Double(n))
    } else {
        Err(NUM)
    }
}
fn bin(op: char, a: &Val, b: &Val) -> R<Val> {
    if let (Val::Err(e), _) | (_, Val::Err(e)) = (a, b) {
        return Err(*e);
    }
    Ok(match op {
        '&' => Val::Str([&*text(a)?, &*text(b)?].concat().into()),
        '=' => Val::Bool(compare(a, b).is_eq()),
        'n' => Val::Bool(compare(a, b).is_ne()),
        '<' => Val::Bool(compare(a, b).is_lt()),
        '>' => Val::Bool(compare(a, b).is_gt()),
        'l' => Val::Bool(compare(a, b).is_le()),
        'g' => Val::Bool(compare(a, b).is_ge()),
        _ => {
            let (x, y) = (num(a)?, num(b)?);
            let near = |n: f64| {
                if n != 0.0 && n.abs() < x.abs() * 1e-15 {
                    0.0
                } else {
                    n
                }
            };
            return fine(match op {
                '+' => near(x + y),
                '-' => near(x - y),
                '*' => x * y,
                '/' if y == 0.0 => return Err(DIV0),
                '/' => x / y,
                _ if x == 0.0 && y == 0.0 => return Err(NUM),
                _ if x == 0.0 && y < 0.0 => return Err(DIV0),
                _ => x.powf(y),
            });
        }
    })
}

/// The value of a cell, worked out anew if anything changed since.
pub fn cell(vm: &mut Vm, s: usize, r: u32, c: u32) -> Val {
    settle(vm);
    work(vm, s, r, c)
}
/// The formula of a cell, unless the cell only shows a part of what one beside it gives.
pub fn own(x: &crate::book::Cell, r: u32, c: u32) -> Option<&Rc<Formula>> {
    x.f.as_ref()
        .filter(|f| !f.spill || f.array.get().is_none_or(|a| (a.r0, a.c0) == (r, c)))
}
/// Formulas whose results fill the cells beside them come first: others see how far those go now.
pub fn settle(vm: &mut Vm) {
    if vm.settled == vm.w.version {
        return;
    }
    vm.settled = vm.w.version;
    if vm.w.sheets.iter().all(|s| !s.spills) {
        return;
    }
    // One result can move the next, so it goes on until none grows or shrinks.
    for _ in 0..50 {
        vm.settled = vm.w.version;
        vm.resized = false;
        for s in 0..vm.w.sheets.len() {
            if !vm.w.sheets[s].spills || vm.w.sheets[s].gone {
                continue;
            }
            let (mut starts, mut lost) = (vec![], vec![]);
            for (r, row) in vm.w.sheets[s].rows.iter().enumerate() {
                for (c, x) in row.iter().enumerate() {
                    let (r, c) = (r as u32, c as u32);
                    let Some((f, a)) =
                        x.f.as_ref()
                            .filter(|f| f.spill)
                            .and_then(|f| Some((f, f.array.get()?)))
                    else {
                        continue;
                    };
                    if (a.r0, a.c0) == (r, c) {
                        starts.push((r, c));
                    } else if !a.has(r, c)
                        || vm.w.sheets[s]
                            .cell(a.r0, a.c0)
                            .f
                            .as_ref()
                            .is_none_or(|x| !Rc::ptr_eq(x, f))
                    {
                        lost.push((r, c));
                    }
                }
            }
            vm.w.sheets[s].spills = !starts.is_empty();
            for (r, c) in lost {
                let x = vm.w.sheets[s].at(r, c);
                (x.v, x.f) = (Val::Empty, None);
                vm.resized = true;
            }
            for (r, c) in starts {
                work(vm, s, r, c);
            }
        }
        if !vm.resized {
            break;
        }
        vm.w.version += 1;
    }
    vm.settled = vm.w.version;
}
/// Works out a formula that fills as many cells as it needs.
fn pour(
    vm: &mut Vm,
    s: usize,
    f: &Rc<Formula>,
    fx: Option<Rc<Fx>>,
    at: &mut At,
    was: u64,
) -> R<()> {
    let old = f.array.get().unwrap_or(Area::one(at.r, at.c));
    let got = match fx {
        None => Err(UNKNOWN),
        Some(fx) => eval(vm, at, &fx).and_then(|x| {
            let (rows, cols) = dims(&x);
            if matches!(x, U(_)) || rows == 0 || cols == 0 {
                return Err(VALUE);
            }
            if rows * cols == 1 {
                return Ok((
                    1,
                    1,
                    vec![match single(vm, at, &x)? {
                        Val::Empty | Val::Missing => Val::Double(0.0),
                        v => plain(&v).map_or(v, Val::Double),
                    }],
                ));
            }
            if rows as u64 + at.r as u64 > ROWS as u64 || cols as u64 + at.c as u64 > COLS as u64 {
                return Err(SPILL);
            }
            let a = Area {
                r0: 0,
                c0: 0,
                r1: rows as u32 - 1,
                c1: cols as u32 - 1,
            };
            Ok((a.rows(), a.cols(), spread(vm, at, &x, &a)?))
        }),
    };
    let (mut rows, mut cols, mut v) = match got {
        Err(DEEP) => {
            f.seen.set(was.min(vm.w.version - 1));
            return Err(DEEP);
        }
        Err(UNKNOWN) => {
            f.seen.set(vm.w.version);
            let n = unknown(vm, s, at.r, at.c, f);
            vm.note(n);
            return Ok(());
        }
        Err(e) => (1, 1, vec![Val::Err(e)]),
        Ok(x) => x,
    };
    let mut a = Area {
        r0: at.r,
        c0: at.c,
        r1: at.r + rows - 1,
        c1: at.c + cols - 1,
    };
    let sheet = &vm.w.sheets[s];
    let taken = sheet.clip(&a).is_some_and(|b| {
        (b.r0..=b.r1).any(|r| {
            (b.c0..=b.c1).any(|c| {
                let x = sheet.cell(r, c);
                (r, c) != (at.r, at.c)
                    && x.f
                        .as_ref()
                        .map_or(!matches!(x.v, Val::Empty), |x| !Rc::ptr_eq(x, f))
            })
        })
    });
    if taken {
        (rows, cols, v) = (1, 1, vec![Val::Err(SPILL)]);
        a = Area::one(at.r, at.c);
    }
    let sheet = &mut vm.w.sheets[s];
    if a != old {
        vm.resized = true;
        if let Some(b) = sheet.clip(&old) {
            for (r, c) in (b.r0..=b.r1)
                .flat_map(|r| (b.c0..=b.c1).map(move |c| (r, c)))
                .filter(|(r, c)| !a.has(*r, *c))
            {
                if sheet
                    .cell(r, c)
                    .f
                    .as_ref()
                    .is_some_and(|x| Rc::ptr_eq(x, f))
                {
                    let x = sheet.at(r, c);
                    (x.v, x.f) = (Val::Empty, None);
                }
            }
        }
    }
    f.array.set(Some(a));
    let mut v = v.into_iter();
    for (r, c) in (0..rows).flat_map(|r| (0..cols).map(move |c| (r, c))) {
        let x = sheet.at(a.r0 + r, a.c0 + c);
        (x.v, x.f) = (v.next().unwrap_or(Val::Empty), Some(f.clone()));
    }
    f.seen.set(vm.w.version);
    Ok(())
}
fn unknown(vm: &Vm, s: usize, r: u32, c: u32, f: &Formula) -> String {
    format!(
        "{}!{}: ={} is not worked out here and keeps its last value until Excel opens the file",
        vm.w.sheets[s].name,
        Area::one(r, c).name(),
        f.text
    )
}
fn work(vm: &mut Vm, s: usize, r: u32, c: u32) -> Val {
    let x = vm.w.sheets[s].cell(r, c);
    match &x.f {
        Some(f) if f.seen.get() != vm.w.version => {}
        _ => return x.v.clone(),
    }
    // Long chains are worked off from their far end, so that they do not fill the stack.
    let mut todo = vec![(s, r, c)];
    while let Some(&(s, r, c)) = todo.last() {
        match value(vm, s, r, c, 0) {
            Err(DEEP) if todo.len() < 2_000_000 => todo.push(vm.deep),
            _ => drop(todo.pop()),
        }
    }
    vm.w.sheets[s].cell(r, c).v.clone()
}
fn value(vm: &mut Vm, s: usize, r: u32, c: u32, deep: u32) -> R<Val> {
    let x = vm.w.sheets[s].cell(r, c);
    let Some(f) = x.f.as_ref().filter(|f| f.seen.get() != vm.w.version) else {
        return Ok(x.v.clone());
    };
    let f: Rc<Formula> = f.clone();
    if f.seen.get() == u64::MAX {
        // It needs itself.
        return Ok(Val::Double(0.0));
    }
    if deep > 60 {
        vm.deep = (s, r, c);
        return Err(DEEP);
    }
    vm.tick().or(Err(UNKNOWN))?;
    let book = vm.w.sheets[s].book;
    let fx =
        f.fx.get_or_init(|| parse(&f.text, &vm.w, book, s).map(Rc::new))
            .clone();
    let was = f.seen.replace(u64::MAX);
    if f.spill {
        let a = f.array.get().unwrap_or(Area::one(r, c));
        let mut at = At {
            book,
            sheet: s,
            r: a.r0,
            c: a.c0,
            arr: true,
            deep: deep + 1,
            lets: vec![],
            calls: 0,
        };
        pour(vm, s, &f, fx, &mut at, was)?;
        return Ok(vm.w.sheets[s].cell(r, c).v.clone());
    }
    let block = f.array.get().filter(|a| a.size() > 1 && a.has(r, c));
    let start = block.map_or((r, c), |a| (a.r0, a.c0));
    let mut at = At {
        book,
        sheet: s,
        r: start.0,
        c: start.1,
        arr: f.array.get().is_some(),
        deep: deep + 1,
        lets: vec![],
        calls: 0,
    };
    let mut grid = Ok(None);
    let got = match &fx {
        Some(fx) => eval(vm, &mut at, fx).and_then(|x| {
            if let Some(a) = block {
                grid = spread(vm, &at, &x, &a).map(Some);
                if let Err(e) = grid {
                    return Err(e);
                }
            }
            single(vm, &at, &x)
        }),
        None => Err(UNKNOWN),
    };
    if let (Some(a), Err(e)) = (block, &got)
        && *e > 0
        && matches!(grid, Ok(None))
    {
        // One error is in all of them.
        grid = Ok(Some(vec![Val::Err(*e); a.size() as usize]));
    }
    f.seen.set(vm.w.version);
    // An array formula fills its block at once.
    if let (Some(a), Ok(Some(values))) = (block, &grid) {
        for (i, v) in values.iter().enumerate() {
            let (i, w) = (i as u32, a.cols());
            let (r, c) = (a.r0 + i / w, a.c0 + i % w);
            if vm.w.sheets[s]
                .cell(r, c)
                .f
                .as_ref()
                .is_some_and(|x| Rc::ptr_eq(x, &f))
            {
                vm.w.sheets[s].at(r, c).v = v.clone();
            }
        }
        f.seen.set(vm.w.version);
        return Ok(vm.w.sheets[s].cell(r, c).v.clone());
    }
    let v = match got {
        Err(DEEP) => {
            f.seen.set(was.min(vm.w.version - 1));
            return Err(DEEP);
        }
        Err(UNKNOWN) => {
            let n = unknown(vm, s, r, c, &f);
            vm.note(n);
            return Ok(vm.w.sheets[s].cell(r, c).v.clone());
        }
        Ok(Val::Empty | Val::Missing) => Val::Double(0.0),
        Ok(Val::Double(n)) => Val::Double(n),
        Ok(v) if plain(&v).is_some() => Val::Double(plain(&v).unwrap()),
        Ok(v) => v,
        Err(e) => Val::Err(e),
    };
    let sheet = &mut vm.w.sheets[s];
    let old = &sheet.cell(r, c).v;
    let same = match (old, &v) {
        (Val::Double(a), Val::Double(b)) => a == b || (a - b).abs() <= a.abs() * 1e-14,
        (Val::Str(a), Val::Str(b)) => a == b,
        (Val::Bool(a), Val::Bool(b)) => a == b,
        (Val::Err(a), Val::Err(b)) => a == b,
        _ => false,
    };
    if !same {
        sheet.at(r, c).v = v.clone();
    }
    Ok(v)
}
/// Works out all formulas.
pub fn all(vm: &mut Vm) {
    settle(vm);
    for s in 0..vm.w.sheets.len() {
        if vm.w.sheets[s].gone {
            continue;
        }
        for r in 0..vm.w.sheets[s].rows.len() {
            for c in 0..vm.w.sheets[s].rows[r].len() {
                if vm.w.sheets[s].rows[r][c]
                    .f
                    .as_ref()
                    .is_some_and(|f| f.seen.get() != vm.w.version)
                {
                    cell(vm, s, r as u32, c as u32);
                }
            }
        }
    }
}
/// Makes sure that a block holds its values of now.
pub fn fresh(vm: &mut Vm, s: usize, a: &Area, deep: u32) -> R<()> {
    let Some(a) = vm.w.sheets[s].clip(a) else {
        return Ok(());
    };
    for r in a.r0..=a.r1 {
        let mut c = a.c0;
        while let Some(x) = vm.w.sheets[s].rows[r as usize]
            .get(c as usize)
            .filter(|_| c <= a.c1)
        {
            if x.f.as_ref().is_some_and(|f| f.seen.get() != vm.w.version) {
                value(vm, s, r, c, deep)?;
            }
            c += 1;
        }
    }
    Ok(())
}
pub fn refresh(vm: &mut Vm, s: usize, a: &Area) {
    settle(vm);
    let Some(a) = vm.w.sheets[s].clip(a) else {
        return;
    };
    for r in a.r0..=a.r1 {
        for c in a.c0..=a.c1 {
            if vm.w.sheets[s]
                .cell(r, c)
                .f
                .as_ref()
                .is_some_and(|f| f.seen.get() != vm.w.version)
            {
                cell(vm, s, r, c);
            }
        }
    }
}

/// Rows and columns of what there is.
pub fn dims(x: &X) -> (usize, usize) {
    match x {
        V(_) | L(_) => (1, 1),
        A(g) => (g.rows, g.cols),
        R(_, a) => (a.rows() as usize, a.cols() as usize),
        U(l) => l
            .first()
            .map_or((0, 0), |(_, a)| (a.rows() as usize, a.cols() as usize)),
    }
}
/// The same without the empty end of whole columns and rows.
pub fn live(w: &World, x: &X) -> (usize, usize) {
    match x {
        R(s, a) => w.sheets[*s]
            .clip(a)
            .map_or((0, 0), |a| (a.rows() as usize, a.cols() as usize)),
        x => dims(x),
    }
}
pub fn pick<'a>(w: &'a World, x: &'a X, r: usize, c: usize) -> &'a Val {
    match x {
        V(v) => v,
        A(g) => g.v.get(r * g.cols + c).unwrap_or(&Val::Empty),
        R(s, a) => &w.sheets[*s].cell(a.r0 + r as u32, a.c0 + c as u32).v,
        U(_) | L(_) => &Val::Empty,
    }
}
/// One value out of a block: the one beside or above the formula.
/// The values of an array formula for its block. One row, column or value goes on for all of it.
fn spread(vm: &mut Vm, at: &At, x: &X, a: &Area) -> R<Vec<Val>> {
    if let R(s, from) = x {
        fresh(vm, *s, from, at.deep)?;
    }
    let (rows, cols) = dims(x);
    let mut o = Vec::with_capacity(a.size() as usize);
    for r in 0..a.rows() as usize {
        for c in 0..a.cols() as usize {
            let (r, c) = (if rows == 1 { 0 } else { r }, if cols == 1 { 0 } else { c });
            o.push(if r >= rows || c >= cols {
                Val::Err(NA)
            } else {
                match pick(&vm.w, x, r, c) {
                    Val::Empty | Val::Missing => Val::Double(0.0),
                    v => plain(v).map_or_else(|| v.clone(), Val::Double),
                }
            });
        }
    }
    Ok(o)
}
pub fn single(vm: &mut Vm, at: &At, x: &X) -> R<Val> {
    match x {
        V(Val::Err(e)) => Err(*e),
        V(v) => Ok(v.clone()),
        A(g) => match g.v.first() {
            Some(Val::Err(e)) => Err(*e),
            v => Ok(v.cloned().unwrap_or(Val::Empty)),
        },
        R(s, a) => {
            let (r, c) = if a.size() == 1 || at.arr {
                (a.r0, a.c0)
            } else if a.c0 == a.c1 && (a.r0..=a.r1).contains(&at.r) {
                (at.r, a.c0)
            } else if a.r0 == a.r1 && (a.c0..=a.c1).contains(&at.c) {
                (a.r0, at.c)
            } else {
                return Err(VALUE);
            };
            match value(vm, *s, r, c, at.deep)? {
                Val::Err(e) => Err(e),
                v => Ok(v),
            }
        }
        U(_) => Err(VALUE),
        L(_) => Err(2050),
    }
}
/// Does it count cell by cell here?
fn many(at: &At, x: &X) -> bool {
    match x {
        A(_) => true,
        R(..) => at.arr && dims(x) != (1, 1),
        _ => false,
    }
}
/// Goes through several blocks together; single rows, columns and values repeat.
fn each(vm: &mut Vm, at: &At, l: &[X], mut f: impl FnMut(&mut Vm, &[Val]) -> R<Val>) -> R<X> {
    let mut x = vec![];
    let mut size = (1, 1);
    for v in l {
        if let R(s, a) = v {
            if many(at, v) {
                fresh(vm, *s, a, at.deep)?;
            } else {
                x.push(V(match single(vm, at, v) {
                    Err(e) if e > 0 => Val::Err(e),
                    v => v?,
                }));
                continue;
            }
        }
        let (r, c) = live(&vm.w, v);
        size = (size.0.max(r), size.1.max(c));
        x.push(v.clone());
    }
    if size.0 * size.1 > 20_000_000 {
        return Err(NUM);
    }
    let full: Vec<_> = x.iter().map(dims).collect();
    let mut o = Vec::with_capacity(size.0 * size.1);
    let mut a = vec![Val::Empty; x.len()];
    for r in 0..size.0 {
        for c in 0..size.1 {
            let mut na = false;
            for (i, v) in x.iter().enumerate() {
                let (rr, cc) = (
                    if full[i].0 == 1 { 0 } else { r },
                    if full[i].1 == 1 { 0 } else { c },
                );
                na |= rr >= full[i].0 || cc >= full[i].1;
                a[i] = pick(&vm.w, v, rr, cc).clone();
            }
            o.push(if na {
                Val::Err(NA)
            } else {
                match f(vm, &a) {
                    Err(e) if e > 0 => Val::Err(e),
                    v => v?,
                }
            });
        }
    }
    Ok(A(Rc::new(Grid {
        rows: size.0,
        cols: size.1,
        v: o,
    })))
}
fn grid(rows: usize, cols: usize, v: Vec<Val>) -> R<X> {
    Ok(A(Rc::new(Grid { rows, cols, v })))
}

pub fn eval(vm: &mut Vm, at: &mut At, e: &Fx) -> R<X> {
    Ok(match e {
        Fx::Lit(Val::Err(e)) => return Err(*e),
        Fx::Lit(v) => V(v.clone()),
        Fx::Ref(s, a) => {
            if vm.w.sheets[*s].gone {
                return Err(REF);
            } else {
                R(*s, *a)
            }
        }
        Fx::Grid(g) => A(g.clone()),
        Fx::Missing => V(Val::Missing),
        Fx::Union(l) => {
            let mut o = vec![];
            for e in l {
                match eval(vm, at, e)? {
                    R(s, a) => o.push((s, a)),
                    U(l) => o.extend(l.iter()),
                    _ => return Err(VALUE),
                }
            }
            U(Rc::new(o))
        }
        Fx::Span(b) => match (eval(vm, at, &b.0)?, eval(vm, at, &b.1)?) {
            (R(s, a), R(_, b)) => R(
                s,
                Area {
                    r0: a.r0.min(b.r0),
                    c0: a.c0.min(b.c0),
                    r1: a.r1.max(b.r1),
                    c1: a.c1.max(b.c1),
                },
            ),
            _ => return Err(REF),
        },
        Fx::Name(n) => {
            if let Some(l) = at.lets.iter().rev().find(|l| l.0 == *n) {
                return Ok(l.1.clone());
            }
            let b = &vm.w.books[at.book];
            let hit = |own: bool| {
                b.names.iter().find(|x| {
                    x.sheet == if own { Some(at.sheet) } else { None }
                        && x.name.to_lowercase() == **n
                })
            };
            if let Some(x) = hit(true).or_else(|| hit(false)) {
                let fx = parse(&x.text, &vm.w, at.book, at.sheet).ok_or(UNKNOWN)?;
                if at.deep > 100 {
                    return Err(NAME);
                }
                at.deep += 1;
                let r = eval(vm, at, &fx);
                at.deep -= 1;
                return r;
            }
            match find_table(&vm.w, at, n) {
                Some((s, t)) => R(s, data(&vm.w.sheets[s].tables[t])),
                None => return more::named(n),
            }
        }
        Fx::Made(m) => L(Rc::new(Lam::Made(m.clone(), at.lets.clone()))),
        Fx::Run(f, args) => {
            let L(f) = eval(vm, at, f)? else {
                return Err(REF);
            };
            let args = args
                .iter()
                .map(|a| quiet(eval(vm, at, a)))
                .collect::<R<_>>()?;
            return more::run(vm, at, &f, args);
        }
        Fx::Meet(b) => match (eval(vm, at, &b.0)?, eval(vm, at, &b.1)?) {
            (R(s, a), R(t, b)) if s == t => R(s, a.meet(&b).ok_or(NULL)?),
            _ => return Err(VALUE),
        },
        Fx::Table(n, cols, part) => {
            let (s, t) = find_table(&vm.w, at, n).ok_or(REF)?;
            let t = &vm.w.sheets[s].tables[t];
            let mut a = match part {
                'a' => t.area,
                'h' if t.head => Area {
                    r1: t.area.r0,
                    ..t.area
                },
                't' if t.total => Area {
                    r0: t.area.r1,
                    ..t.area
                },
                '@' if (t.area.r0..=t.area.r1).contains(&at.r) => Area {
                    r0: at.r,
                    r1: at.r,
                    ..t.area
                },
                'd' => data(t),
                _ => return Err(REF),
            };
            if let Some((x, y)) = cols {
                let find = |n: &str| {
                    t.cols
                        .iter()
                        .position(|c| c.to_lowercase() == *n)
                        .map(|i| i as u32)
                        .ok_or(REF)
                };
                (a.c0, a.c1) = (t.area.c0 + find(x)?, t.area.c0 + find(y)?);
            }
            R(s, a)
        }
        Fx::Bin(op, b) => {
            let (x, y) = (eval(vm, at, &b.0)?, eval(vm, at, &b.1)?);
            if many(at, &x) || many(at, &y) {
                return each(vm, at, &[x, y], |_, v| bin(*op, &v[0], &v[1]));
            }
            let (x, y) = (single(vm, at, &x)?, single(vm, at, &y)?);
            V(bin(*op, &x, &y)?)
        }
        Fx::Neg(x) | Fx::Pct(x) => {
            let k = eval(vm, at, x)?;
            let m = if matches!(e, Fx::Neg(_)) { -1.0 } else { 0.01 };
            if many(at, &k) {
                return each(vm, at, &[k], |_, v| Ok(Val::Double(num(&v[0])? * m)));
            }
            V(Val::Double(num(&single(vm, at, &k)?)? * m))
        }
        Fx::Call(f, name, args) => return call(vm, at, *f, name, args),
    })
}
fn data(t: &crate::book::Table) -> Area {
    Area {
        r0: t.area.r0 + t.head as u32,
        r1: t.area.r1 - t.total as u32,
        ..t.area
    }
}
fn find_table(w: &World, at: &At, n: &str) -> Option<(usize, usize)> {
    w.books[at.book].sheets.iter().find_map(|&s| {
        let t = w.sheets[s].tables.iter().position(|t| {
            if n.is_empty() {
                s == at.sheet && t.area.has(at.r, at.c)
            } else {
                t.name.to_lowercase() == n
            }
        })?;
        Some((s, t))
    })
}

/// Functions that look at their arguments one by one, or not at all; the rest go to `apply`.
fn call(vm: &mut Vm, at: &mut At, f: F, name: &str, a: &[Fx]) -> R<X> {
    let one = |vm: &mut Vm, at: &mut At, e: &Fx| -> R<Val> {
        let x = eval(vm, at, e)?;
        single(vm, at, &x)
    };
    let arg = |i: usize| a.get(i).ok_or(VALUE);
    Ok(match f {
        F::if_ => {
            let c = eval(vm, at, arg(0)?)?;
            if many(at, &c) {
                let y = if a.len() > 1 {
                    quiet(eval(vm, at, &a[1]))?
                } else {
                    V(true.into())
                };
                let n = if a.len() > 2 {
                    quiet(eval(vm, at, &a[2]))?
                } else {
                    V(false.into())
                };
                return each(vm, at, &[c, y, n], |_, v| {
                    Ok(if truth(&v[0])? {
                        v[1].clone()
                    } else {
                        v[2].clone()
                    })
                });
            }
            let c = single(vm, at, &c)?;
            match a.get(if truth(&c)? { 1 } else { 2 }) {
                Some(Fx::Missing) => V(0.0.into()),
                Some(e) => eval(vm, at, e)?,
                None => V(truth(&c)?.into()),
            }
        }
        F::ifs => {
            for (i, p) in a.chunks(2).enumerate() {
                let x = eval(vm, at, &p[0])?;
                if many(at, &x) {
                    // From here on every cell takes its own way.
                    let mut l = vec![x, quiet(eval(vm, at, p.get(1).ok_or(VALUE)?))?];
                    for e in &a[2 * i + 2..] {
                        l.push(quiet(eval(vm, at, e))?);
                    }
                    return each(vm, at, &l, |_, v| {
                        v.chunks(2)
                            .find_map(|p| match truth(&p[0]) {
                                Ok(true) => Some(Ok(p[1].clone())),
                                Ok(false) => None,
                                Err(e) => Some(Err(e)),
                            })
                            .unwrap_or(Err(NA))
                    });
                }
                let v = single(vm, at, &x)?;
                if truth(&v)? {
                    return eval(vm, at, p.get(1).ok_or(VALUE)?);
                }
            }
            return Err(NA);
        }
        F::iferror | F::ifna => {
            let hit = |e: i32| if f == F::ifna { e == NA } else { e > 0 };
            match eval(vm, at, arg(0)?) {
                Err(e) if hit(e) => eval(vm, at, arg(1)?)?,
                Err(e) => return Err(e),
                Ok(x) if many(at, &x) => {
                    let y = eval(vm, at, arg(1)?)?;
                    each(vm, at, &[x, y], |_, v| {
                        Ok(if matches!(v[0], Val::Err(e) if hit(e)) {
                            v[1].clone()
                        } else {
                            v[0].clone()
                        })
                    })?
                }
                Ok(x) => match single(vm, at, &x) {
                    Err(e) if hit(e) => eval(vm, at, arg(1)?)?,
                    v => V(v?),
                },
            }
        }
        F::switch => {
            let x = eval(vm, at, arg(0)?)?;
            if many(at, &x) {
                let mut l = vec![x];
                for e in &a[1..] {
                    l.push(quiet(eval(vm, at, e))?);
                }
                return each(vm, at, &l, |_, v| {
                    v[1..]
                        .chunks(2)
                        .find(|p| p.len() == 1 || compare(&p[0], &v[0]).is_eq())
                        .map(|p| p[p.len() - 1].clone())
                        .ok_or(NA)
                });
            }
            let v = single(vm, at, &x)?;
            let l = &a[1..];
            for p in l.chunks(2) {
                if p.len() == 1 {
                    return eval(vm, at, &p[0]);
                }
                if compare(&one(vm, at, &p[0])?, &v).is_eq() {
                    return eval(vm, at, &p[1]);
                }
            }
            return Err(NA);
        }
        F::choose => {
            let x = eval(vm, at, arg(0)?)?;
            if many(at, &x) {
                let mut l = vec![x];
                for e in &a[1..] {
                    l.push(quiet(eval(vm, at, e))?);
                }
                return each(vm, at, &l, |_, v| {
                    let i = num(&v[0])? as usize;
                    if i == 0 {
                        Err(VALUE)
                    } else {
                        v.get(i).cloned().ok_or(VALUE)
                    }
                });
            }
            let i = num(&single(vm, at, &x)?)? as usize;
            return eval(vm, at, if i == 0 { return Err(VALUE) } else { arg(i)? });
        }
        F::let_ => {
            let had = at.lets.len();
            for p in a[..a.len().saturating_sub(1)].chunks(2) {
                let Fx::Name(n) = &p[0] else { return Err(NAME) };
                let v = quiet(eval(vm, at, p.get(1).ok_or(VALUE)?))?;
                at.lets.push((n.clone(), v));
            }
            let r = eval(vm, at, a.last().ok_or(VALUE)?);
            at.lets.truncate(had);
            r?
        }
        F::row | F::column if a.is_empty() => {
            V((if f == F::row { at.r } else { at.c } as f64 + 1.0).into())
        }
        F::isref => V(matches!(eval(vm, at, arg(0)?), Ok(R(..) | U(_))).into()),
        F::iserror | F::iserr | F::isna | F::error_type => {
            let test = move |v: &Val| -> R<Val> {
                let e = match v {
                    Val::Err(e) => Some(*e),
                    _ => None,
                };
                Ok(match f {
                    F::iserror => e.is_some().into(),
                    F::isna => (e == Some(NA)).into(),
                    F::iserr => e.is_some_and(|e| e != NA).into(),
                    _ => Val::Double(
                        [NULL, DIV0, VALUE, REF, NAME, NUM, NA]
                            .iter()
                            .position(|x| Some(*x) == e)
                            .ok_or(NA)? as f64
                            + 1.0,
                    ),
                })
            };
            let x = quiet(eval(vm, at, arg(0)?))?;
            if many(at, &x) {
                return each(vm, at, &[x], |_, v| test(&v[0]));
            }
            V(test(&match single(vm, at, &x) {
                Err(e) if e > 0 => Val::Err(e),
                v => v?,
            })?)
        }
        F::single => {
            let was = std::mem::replace(&mut at.arr, false);
            let x = eval(vm, at, arg(0)?).and_then(|x| single(vm, at, &x));
            at.arr = was;
            V(x?)
        }
        F::map | F::reduce | F::scan | F::byrow | F::bycol | F::makearray => {
            more::over(vm, at, f, a)?
        }
        F::type_ if matches!(arg(0)?, Fx::Grid(_)) => V(64.0.into()),
        F::isomitted => V(matches!(eval(vm, at, arg(0)?)?, V(Val::Missing)).into()),
        F::other => {
            // A function made by LET, or one that a name of the workbook stands for.
            if let Ok(L(g)) = eval(vm, at, &Fx::Name(name.into())) {
                let mut l = vec![];
                for e in a {
                    l.push(quiet(eval(vm, at, e))?);
                }
                return more::run(vm, at, &g, l);
            }
            // A function of the workbook's own macros.
            let mut l = vec![];
            for e in a {
                l.push(quiet(eval(vm, at, e))?);
            }
            match vm.udf(name, at.clone(), l) {
                Some(v) => from_val(v?),
                None if a.is_empty() && !name.contains('.') => return Err(NAME),
                None => return Err(UNKNOWN),
            }
        }
        _ => {
            let was = at.arr;
            at.arr |= matches!(
                f,
                F::sumproduct
                    | F::mmult
                    | F::minverse
                    | F::filter
                    | F::sort
                    | F::sortby
                    | F::unique
                    | F::lookup
                    | F::xlookup
                    | F::xmatch
                    | F::frequency
                    | F::linest
                    | F::logest
                    | F::trend
                    | F::growth
            );
            let mut l = Vec::with_capacity(a.len());
            for e in a {
                match eval(vm, at, e) {
                    // COUNT and its like pass over errors.
                    Err(e)
                        if e > 0
                            && matches!(
                                f,
                                F::count
                                    | F::counta
                                    | F::type_
                                    | F::isblank
                                    | F::istext
                                    | F::isnumber
                                    | F::isnontext
                                    | F::islogical
                                    | F::aggregate
                                    | F::formulatext
                                    | F::cell
                                    | F::torow
                                    | F::tocol
                                    | F::expand
                                    | F::hstack
                                    | F::vstack
                                    | F::filter
                                    | F::xlookup
                                    | F::hyperlink
                                    | F::arraytotext
                                    | F::valuetotext
                            ) =>
                    {
                        l.push(V(Val::Err(e)))
                    }
                    x => l.push(x?),
                }
            }
            if !was
                && matches!(f, F::lookup | F::xlookup | F::xmatch)
                && matches!(l[..], [R(..), ..])
            {
                // Outside array formulas a block to look for means its cell beside the formula.
                at.arr = false;
                let v = single(vm, at, &l[0]);
                at.arr = true;
                l[0] = V(v?);
            }
            let r = apply(vm, at, f, l);
            at.arr = was;
            r?
        }
    })
}
pub fn quiet(x: R<X>) -> R<X> {
    match x {
        Err(e) if e > 0 => Ok(V(Val::Err(e))),
        x => x,
    }
}

/// All numbers that a function such as SUM sees.
pub fn numbers(vm: &mut Vm, at: &At, l: &[X]) -> R<Vec<f64>> {
    let mut o = vec![];
    for x in l {
        numbers_in(vm, at, x, &mut o)?;
    }
    Ok(o)
}
fn numbers_in(vm: &mut Vm, at: &At, x: &X, o: &mut Vec<f64>) -> R<()> {
    match x {
        V(Val::Missing) => o.push(0.0),
        V(v) => o.push(num(v)?),
        U(l) => {
            for (s, a) in l.iter() {
                numbers_in(vm, at, &R(*s, *a), o)?;
            }
        }
        x => {
            if let R(s, a) = x {
                fresh(vm, *s, a, at.deep)?;
            }
            let (r, c) = live(&vm.w, x);
            for i in 0..r {
                for j in 0..c {
                    match pick(&vm.w, x, i, j) {
                        Val::Err(e) => return Err(*e),
                        v => o.extend(plain(v)),
                    }
                }
            }
        }
    }
    Ok(())
}
/// What COUNTIF and its family look for.
pub struct Rule {
    op: char,
    v: Val,
    wild: bool,
}
impl Rule {
    pub fn new(v: &Val) -> Rule {
        let Val::Str(s) = v else {
            return Rule {
                op: '=',
                v: if matches!(v, Val::Empty) {
                    0.0.into()
                } else {
                    v.clone()
                },
                wild: false,
            };
        };
        let (op, t) = [
            ("<=", 'l'),
            (">=", 'g'),
            ("<>", 'n'),
            ("=", '='),
            ("<", '<'),
            (">", '>'),
        ]
        .iter()
        .find_map(|o| Some((o.1, s.strip_prefix(o.0)?)))
        .unwrap_or(('=', s));
        let v = match num(&t.into()) {
            Ok(n) if !t.is_empty() => Val::Double(n),
            _ if t.eq_ignore_ascii_case("true") => true.into(),
            _ if t.eq_ignore_ascii_case("false") => false.into(),
            _ if t.is_empty() && s.is_empty() => {
                return Rule {
                    op: 'b',
                    v: Val::Empty,
                    wild: false,
                };
            }
            _ if t.is_empty() => Val::Empty,
            _ if t.starts_with('#')
                && err_text(err_code(&t.to_uppercase())) == t.to_uppercase() =>
            {
                Val::Err(err_code(&t.to_uppercase()))
            }
            _ => Val::Str(t.to_lowercase().into()),
        };
        let wild = matches!(op, '=' | 'n') && t.contains(['*', '?', '~']);
        Rule { op, v, wild }
    }
    pub fn fits(&self, x: &Val) -> bool {
        if self.op == 'b' {
            return matches!(x, Val::Empty) || matches!(x, Val::Str(s) if s.is_empty());
        }
        let eq = match (&self.v, x) {
            (Val::Empty, x) => matches!(x, Val::Empty),
            (Val::Str(p), Val::Str(s)) if self.wild => wild(s, p),
            (Val::Str(p), Val::Str(s)) => s.to_lowercase() == **p,
            (Val::Double(n), Val::Str(s)) => {
                read_num(s) == Some(*n) && matches!(self.op, '=' | 'n')
            }
            (Val::Double(_), Val::Bool(_) | Val::Empty) | (Val::Bool(_), Val::Double(_)) => false,
            (v, x) => compare(v, x).is_eq(),
        };
        match self.op {
            '=' => eq,
            'n' => !eq,
            op => {
                let same = matches!(
                    (&self.v, x),
                    (Val::Str(_), Val::Str(_)) | (Val::Bool(_), Val::Bool(_))
                ) || matches!(self.v, Val::Double(_)) && plain(x).is_some();
                let o = compare(x, &self.v);
                same && match op {
                    '<' => o.is_lt(),
                    '>' => o.is_gt(),
                    'l' => o.is_le(),
                    _ => o.is_ge(),
                }
            }
        }
    }
}
/// * and ? with ~ before them when they are meant as they stand.
pub fn wild(s: &str, p: &str) -> bool {
    if !p.contains(['*', '?']) {
        return s.to_lowercase() == p.replace('~', "").to_lowercase();
    }
    let mut o = String::new();
    let mut it = p.chars();
    while let Some(c) = it.next() {
        match c {
            '~' => match it.next() {
                Some(c @ ('*' | '?')) => {
                    o.push('[');
                    o.push(c);
                    o.push(']')
                }
                Some(c) => o.push(c),
                None => {}
            },
            '#' | '[' => {
                o.push('[');
                o.push(c);
                o.push(']')
            }
            c => o.push(c),
        }
    }
    like(s, &o, true)
}
/// Where a value is in a row or column. `how`: 0 the same, 1 the same or the next smaller, -1 or the next larger, 2 with * and ?
fn find(vm: &mut Vm, at: &At, key: &Val, x: &X, how: i32, back: bool) -> R<usize> {
    if let R(s, a) = x {
        fresh(vm, *s, a, at.deep)?;
    }
    let (r, c) = live(&vm.w, x);
    let down = dims(x).1 == 1 || dims(x).0 > 1 && dims(x).1 != 1 && r >= c;
    let n = if down { r } else { c };
    let (w, text) = (
        &vm.w,
        if let (2, Val::Str(s)) = (how, key) {
            Some(s).filter(|s| s.contains(['*', '?', '~']))
        } else {
            None
        },
    );
    let get = |i: usize| {
        if down {
            pick(w, x, i, 0)
        } else {
            pick(w, x, 0, i)
        }
    };
    let kind = |v: &Val| match v {
        Val::Str(_) => 1,
        Val::Bool(_) => 2,
        Val::Err(_) | Val::Empty => 3,
        _ => 0,
    };
    let me = if matches!(key, Val::Empty) {
        0
    } else {
        kind(key)
    };
    let same = |v: &Val| match text {
        Some(p) => matches!(v, Val::Str(s) if wild(s, p)),
        None => kind(v) == me && compare(v, key).is_eq(),
    };
    let exact = if back {
        (0..n).rev().find(|i| same(get(*i)))
    } else {
        (0..n).find(|i| same(get(*i)))
    };
    if matches!(how, 0 | 2) || exact.is_some() && how == -1 {
        return exact.ok_or(NA);
    }
    let mut best: Option<usize> = None;
    for i in 0..n {
        let v = get(i);
        if kind(v) != me {
            continue;
        }
        let o = compare(v, key);
        if how == 1 && o.is_le() || how == -1 && o.is_ge() {
            // The last of equals, as a sorted search ends there.
            if best.is_none_or(|b| {
                let o = compare(v, get(b));
                if how == 1 { o.is_ge() } else { o.is_le() }
            }) {
                best = Some(i);
            }
        }
    }
    best.ok_or(NA)
}
fn round_to(n: f64, d: i32) -> f64 {
    let v = if d >= 0 {
        format::round_text(n.abs(), d.min(300) as usize)
            .parse()
            .unwrap_or(n.abs())
    } else {
        let k = 10f64.powi(-d);
        (n.abs() / k).round() * k
    };
    if n < 0.0 { -v } else { v }
}
fn months(n: f64, m: i32) -> f64 {
    let (y, mo, d) = ymd(n);
    let last = ymd(serial(y, mo as i32 + m + 1, 0)).2;
    serial(y, mo as i32 + m, (d.min(last)) as i32)
}
fn work_day(n: f64, off: &[f64]) -> bool {
    !matches!(format::weekday(n), 1 | 7) && !off.contains(&n)
}

/// Runs a function on arguments that are worked out already.
pub fn apply(vm: &mut Vm, at: &At, f: F, l: Vec<X>) -> R<X> {
    let has = |i: usize| l.get(i).is_some_and(|x| !matches!(x, V(Val::Missing)));
    // Functions that once came with an add-in take no ranges here, only blocks that are worked out.
    if at.arr
        && more::from_pack(f)
        && l.iter()
            .take(
                if matches!(
                    f,
                    F::networkdays | F::workday | F::networkdays_intl | F::workday_intl
                ) {
                    2
                } else {
                    9
                },
            )
            .any(|x| matches!(x, R(_, a) if a.size() > 1))
    {
        return Err(VALUE);
    }
    // A list where one value stands gives a list of answers.
    let lists = more::listed(f, l.len());
    if lists.iter().any(|i| l.get(*i).is_some_and(|x| many(at, x))) {
        let part: Vec<X> = lists.iter().filter_map(|i| l.get(*i).cloned()).collect();
        return each(vm, at, &part, |vm, v| {
            let mut l = l.clone();
            for (i, v) in lists.iter().zip(v) {
                l[*i] = V(v.clone());
            }
            let x = apply(vm, at, f, l)?;
            single(vm, at, &x)
        });
    }
    // One value for each argument; many of them go through together.
    let simple = more::each_cell(f)
        || matches!(
            f,
            F::abs
                | F::int
                | F::round
                | F::roundup
                | F::rounddown
                | F::mround
                | F::ceiling
                | F::ceiling_math
                | F::floor
                | F::floor_math
                | F::mod_
                | F::power
                | F::sqrt
                | F::exp
                | F::ln
                | F::log
                | F::log10
                | F::sin
                | F::cos
                | F::tan
                | F::asin
                | F::acos
                | F::atan
                | F::atan2
                | F::sinh
                | F::cosh
                | F::tanh
                | F::degrees
                | F::radians
                | F::sign
                | F::trunc
                | F::even
                | F::odd
                | F::fact
                | F::combin
                | F::permut
                | F::quotient
                | F::rand
                | F::randbetween
                | F::pi
                | F::len
                | F::left
                | F::right
                | F::mid
                | F::upper
                | F::lower
                | F::proper
                | F::trim
                | F::clean
                | F::text
                | F::value
                | F::find
                | F::search
                | F::substitute
                | F::replace
                | F::rept
                | F::exact
                | F::char
                | F::code
                | F::unichar
                | F::unicode
                | F::t
                | F::n
                | F::numbervalue
                | F::dollar
                | F::fixed
                | F::not
                | F::true_
                | F::false_
                | F::na
                | F::isblank
                | F::isnumber
                | F::istext
                | F::isnontext
                | F::islogical
                | F::iseven
                | F::isodd
                | F::type_
                | F::date
                | F::time
                | F::today
                | F::now
                | F::year
                | F::month
                | F::day
                | F::hour
                | F::minute
                | F::second
                | F::weekday
                | F::weeknum
                | F::isoweeknum
                | F::edate
                | F::eomonth
                | F::datevalue
                | F::timevalue
                | F::datedif
                | F::days
                | F::days360
                | F::yearfrac
                | F::address
                | F::pmt
                | F::pv
                | F::fv
                | F::nper
                | F::rate
                | F::ipmt
                | F::ppmt
                | F::sln
                | F::bitand
                | F::bitor
                | F::bitxor
                | F::bin2dec
                | F::dec2bin
                | F::hex2dec
                | F::dec2hex
                | F::norm_s_dist
                | F::norm_dist
                | F::norm_s_inv
                | F::normsdist
                | F::normsinv
        );
    if simple {
        if l.iter().any(|x| many(at, x)) {
            return each(vm, at, &l, |vm, v| scalar(vm, f, v));
        }
        let mut v = Vec::with_capacity(l.len());
        for x in &l {
            v.push(match single(vm, at, x) {
                Err(e)
                    if e > 0
                        && matches!(
                            f,
                            F::isblank
                                | F::isnumber
                                | F::istext
                                | F::isnontext
                                | F::islogical
                                | F::type_
                                | F::valuetotext
                        ) =>
                {
                    Val::Err(e)
                }
                x => x?,
            });
        }
        return Ok(V(scalar(vm, f, &v)?));
    }
    let need = |i: usize| l.get(i).ok_or(VALUE);
    macro_rules! val {
        ($i:expr) => {
            single(vm, at, need($i)?)?
        };
    }
    macro_rules! num_or {
        ($i:expr, $d:expr) => {
            if has($i) { num(&val!($i))? } else { $d }
        };
    }
    macro_rules! ready {
        ($i:expr) => {
            if let R(s, a) = need($i)? {
                fresh(vm, *s, a, at.deep)?;
            }
        };
    }
    let mean = |v: &[f64]| v.iter().sum::<f64>() / v.len() as f64;
    let spread = |v: &[f64], whole: bool| -> R<f64> {
        let n = v.len() as f64 - if whole { 0.0 } else { 1.0 };
        if n <= 0.0 {
            return Err(DIV0);
        }
        let m = mean(v);
        Ok(v.iter().map(|x| (x - m) * (x - m)).sum::<f64>() / n)
    };
    Ok(V(match f {
        F::sum => fine(numbers(vm, at, &l)?.iter().sum())?,
        F::average => {
            let v = numbers(vm, at, &l)?;
            if v.is_empty() {
                return Err(DIV0);
            }
            fine(mean(&v))?
        }
        F::min | F::max => {
            let v = numbers(vm, at, &l)?;
            fine(
                v.iter()
                    .copied()
                    .reduce(|a, b| if f == F::min { a.min(b) } else { a.max(b) })
                    .unwrap_or(0.0),
            )?
        }
        F::product => {
            let v = numbers(vm, at, &l)?;
            fine(if v.is_empty() {
                0.0
            } else {
                v.iter().product()
            })?
        }
        F::sumsq => fine(numbers(vm, at, &l)?.iter().map(|x| x * x).sum())?,
        F::median | F::mode | F::mode_sngl | F::geomean => {
            let mut v = numbers(vm, at, &l)?;
            if v.is_empty() {
                return Err(if matches!(f, F::mode | F::mode_sngl) {
                    NA
                } else {
                    NUM
                });
            }
            if f == F::geomean {
                return if v.iter().any(|x| *x <= 0.0) {
                    Err(NUM)
                } else {
                    Ok(V(fine(
                        (v.iter().map(|x| x.ln()).sum::<f64>() / v.len() as f64).exp(),
                    )?))
                };
            }
            if f != F::median {
                let mut frequencies = HashMap::new();
                for (position, number) in v.iter().copied().enumerate() {
                    if !number.is_nan() {
                        // Equal zeros share a count; retain the first original value.
                        let key = if number == 0.0 { 0 } else { number.to_bits() };
                        frequencies.entry(key).or_insert((0usize, position)).0 += 1;
                    }
                }
                let (_, first) = frequencies
                    .into_values()
                    .filter(|&(count, _)| count > 1)
                    .max_by_key(|&(count, position)| (count, Reverse(position)))
                    .ok_or(NA)?;
                return Ok(V(v[first].into()));
            }
            v.sort_by(f64::total_cmp);
            let m = v.len() / 2;
            fine(if v.len() % 2 == 1 {
                v[m]
            } else {
                (v[m - 1] + v[m]) / 2.0
            })?
        }
        F::stdev | F::stdev_s | F::stdevp | F::stdev_p | F::var | F::var_s | F::varp | F::var_p => {
            let v = numbers(vm, at, &l)?;
            let s = spread(&v, matches!(f, F::stdevp | F::stdev_p | F::varp | F::var_p))?;
            fine(
                if matches!(f, F::stdev | F::stdev_s | F::stdevp | F::stdev_p) {
                    s.sqrt()
                } else {
                    s
                },
            )?
        }
        F::large | F::small | F::percentile | F::percentile_inc | F::quartile | F::quartile_inc => {
            let mut v = numbers(vm, at, &l[..1])?;
            v.sort_by(f64::total_cmp);
            let k = num(&val!(1))?;
            if v.is_empty() {
                return Err(NUM);
            }
            if matches!(f, F::large | F::small) {
                let k = if f == F::small { k.trunc() } else { k.ceil() } as usize;
                if k == 0 || k > v.len() {
                    return Err(NUM);
                }
                return Ok(V(v[if f == F::small { k - 1 } else { v.len() - k }].into()));
            }
            let k = if matches!(f, F::quartile | F::quartile_inc) {
                k.trunc() / 4.0
            } else {
                k
            };
            if !(0.0..=1.0).contains(&k) {
                return Err(NUM);
            }
            let p = k * (v.len() - 1) as f64;
            let i = p as usize;
            fine(v[i] + (p - i as f64) * (v.get(i + 1).unwrap_or(&v[i]) - v[i]))?
        }
        F::rank | F::rank_eq => {
            let (n, v, up) = (
                num(&val!(0))?,
                numbers(vm, at, &l[1..2])?,
                num_or!(2, 0.0) != 0.0,
            );
            if !v.contains(&n) {
                return Err(NA);
            }
            Val::Double(
                1.0 + v
                    .iter()
                    .filter(|x| if up { **x < n } else { **x > n })
                    .count() as f64,
            )
        }
        F::gcd | F::lcm => {
            let g = |mut a: f64, mut b: f64| {
                while b != 0.0 {
                    (a, b) = (b, a % b);
                }
                a
            };
            let v: Vec<f64> = numbers(vm, at, &l)?.iter().map(|x| x.trunc()).collect();
            if v.iter().any(|x| *x < 0.0) {
                return Err(NUM);
            }
            fine(
                v.into_iter()
                    .reduce(|a, b| {
                        if f == F::gcd {
                            g(a, b)
                        } else if a == 0.0 || b == 0.0 {
                            0.0
                        } else {
                            a / g(a, b) * b
                        }
                    })
                    .unwrap_or(0.0),
            )?
        }
        F::correl | F::slope | F::intercept | F::rsq | F::forecast | F::forecast_linear => {
            let k = matches!(f, F::forecast | F::forecast_linear) as usize;
            ready!(k);
            ready!(k + 1);
            let (r, c) = dims(&l[k]);
            let mut p = vec![];
            for i in 0..r.min(ROWS as usize) {
                for j in 0..c {
                    if let (Some(y), Some(x)) = (
                        plain(pick(&vm.w, &l[k], i, j)),
                        plain(pick(&vm.w, &l[k + 1], i, j)),
                    ) {
                        p.push((x, y));
                    }
                }
            }
            let n = p.len() as f64;
            let (mx, my) = (
                p.iter().map(|p| p.0).sum::<f64>() / n,
                p.iter().map(|p| p.1).sum::<f64>() / n,
            );
            let s = |f: &dyn Fn(&(f64, f64)) -> f64| p.iter().map(f).sum::<f64>();
            let (xy, xx, yy) = (
                s(&|p| (p.0 - mx) * (p.1 - my)),
                s(&|p| (p.0 - mx).powi(2)),
                s(&|p| (p.1 - my).powi(2)),
            );
            if p.is_empty() || xx == 0.0 {
                return Err(DIV0);
            }
            let b = xy / xx;
            fine(match f {
                F::slope => b,
                F::intercept => my - b * mx,
                F::correl => xy / (xx * yy).sqrt(),
                F::rsq => xy * xy / (xx * yy),
                _ => my + b * (num(&val!(0))? - mx),
            })?
        }
        F::count | F::counta => {
            let mut n = 0usize;
            for x in &l {
                let parts = match x {
                    U(p) => p.iter().map(|(s, a)| R(*s, *a)).collect(),
                    x => vec![x.clone()],
                };
                for x in parts {
                    if let V(v) = &x {
                        n += (f == F::counta || num(v).is_ok()) as usize;
                        continue;
                    }
                    if let R(s, a) = &x {
                        fresh(vm, *s, a, at.deep)?;
                    }
                    let (r, c) = live(&vm.w, &x);
                    for i in 0..r {
                        n += (0..c)
                            .filter(|j| {
                                let v = pick(&vm.w, &x, i, *j);
                                if f == F::count {
                                    plain(v).is_some()
                                } else {
                                    !matches!(v, Val::Empty)
                                }
                            })
                            .count();
                    }
                }
            }
            n.into()
        }
        F::countblank => {
            ready!(0);
            let (r, c) = live(&vm.w, &l[0]);
            let full = (0..r)
                .map(|i| {
                    (0..c)
                        .filter(|j| match pick(&vm.w, &l[0], i, *j) {
                            Val::Empty => false,
                            Val::Str(s) => !s.is_empty(),
                            _ => true,
                        })
                        .count()
                })
                .sum::<usize>();
            let (r, c) = dims(&l[0]);
            Val::Double((r * c - full) as f64)
        }
        F::subtotal | F::aggregate => {
            let k = num(&val!(0))? as i32;
            let first = if f == F::aggregate { 2 } else { 1 };
            if f == F::aggregate && (14..=19).contains(&k) {
                // These take a block that was worked out, and one number more.
                ready!(2);
                let mut g = more::grab(vm, at, &l[2])?;
                if matches!(num_or!(1, 0.0) as i32, 2 | 3 | 6 | 7) {
                    g.v.retain(|v| !matches!(v, Val::Err(_)));
                }
                let g = X::A(Rc::new(Grid {
                    rows: g.v.len(),
                    cols: 1,
                    v: g.v,
                }));
                let f = [
                    F::large,
                    F::small,
                    F::percentile_inc,
                    F::quartile_inc,
                    F::percentile_exc,
                    F::quartile_exc,
                ][k as usize - 14];
                return apply(vm, at, f, vec![g, need(3)?.clone()]);
            }
            let deaf = f == F::aggregate && matches!(num_or!(1, 0.0) as i32, 2 | 3 | 6 | 7);
            let skip_hidden =
                k > 100 || f == F::aggregate && matches!(num_or!(1, 0.0) as i32, 1 | 3 | 5 | 7);
            let mut v = vec![];
            for x in &l[first.min(l.len())..] {
                let R(s, a) = x else {
                    if f == F::aggregate {
                        break;
                    } else {
                        return Err(VALUE);
                    }
                };
                fresh(vm, *s, a, at.deep)?;
                let sheet = &vm.w.sheets[*s];
                let Some(a) = sheet.clip(a) else { continue };
                let filter = sheet.part("autoFilter").is_some();
                for r in a.r0..=a.r1 {
                    if (skip_hidden || filter) && sheet.info.get(&r).is_some_and(|i| i.hidden) {
                        continue;
                    }
                    for c in a.c0..=a.c1 {
                        let x = sheet.cell(r, c);
                        // Other subtotals inside do not count twice.
                        if x.f.as_ref().is_some_and(|f| {
                            let t = f.text.to_ascii_uppercase();
                            t.contains("SUBTOTAL(") || t.contains("AGGREGATE(")
                        }) || deaf && matches!(x.v, Val::Err(_))
                        {
                            continue;
                        }
                        v.push(x.v.clone());
                    }
                }
            }
            let g = match k % 100 {
                1 => F::average,
                2 => F::count,
                3 => F::counta,
                4 => F::max,
                5 => F::min,
                6 => F::product,
                7 => F::stdev,
                8 => F::stdevp,
                9 => F::sum,
                10 => F::var,
                11 => F::varp,
                12 => F::median,
                13 => F::mode_sngl,
                _ => return Err(VALUE),
            };
            let mut a = vec![A(Rc::new(Grid {
                rows: v.len(),
                cols: 1,
                v,
            }))];
            a.extend(l.get(3).filter(|_| f == F::aggregate).cloned());
            return apply(vm, at, g, a);
        }
        F::sumproduct => {
            let mut size = None;
            for (i, item) in l.iter().enumerate() {
                ready!(i);
                let d = dims(item);
                if *size.get_or_insert(d) != d {
                    return Err(VALUE);
                }
            }
            let (mut r, mut c) = size.ok_or(VALUE)?;
            for x in &l {
                let d = live(&vm.w, x);
                (r, c) = (r.min(d.0), c.min(d.1));
            }
            let mut t = 0.0;
            for i in 0..r {
                for j in 0..c {
                    let mut p = 1.0;
                    for x in &l {
                        p *= match pick(&vm.w, x, i, j) {
                            Val::Err(e) => return Err(*e),
                            v => plain(v).unwrap_or(0.0),
                        };
                    }
                    t += p;
                }
            }
            fine(t)?
        }
        F::sumif
        | F::averageif
        | F::countif
        | F::countifs
        | F::sumifs
        | F::averageifs
        | F::maxifs
        | F::minifs => {
            // Where the values are, and the pairs of block and rule.
            let (vals, pairs): (Option<usize>, Vec<(usize, usize)>) = match f {
                F::sumif | F::averageif => (Some(if has(2) { 2 } else { 0 }), vec![(0, 1)]),
                F::countif | F::countifs => {
                    (None, (0..l.len() / 2).map(|i| (2 * i, 2 * i + 1)).collect())
                }
                _ => (
                    Some(0),
                    (0..l.len().saturating_sub(1) / 2)
                        .map(|i| (2 * i + 1, 2 * i + 2))
                        .collect(),
                ),
            };
            if pairs.is_empty() || l.len() < 2 {
                return Err(VALUE);
            }
            let mut rules = vec![];
            for (b, r) in &pairs {
                ready!(*b);
                rules.push((
                    *b,
                    Rule::new(&match single(vm, at, &l[*r]) {
                        Err(e) if e > 0 => Val::Err(e),
                        v => v?,
                    }),
                ));
            }
            let blank = rules.iter().all(|r| r.1.fits(&Val::Empty));
            let size = dims(&l[pairs[0].0]);
            if !matches!(f, F::sumif | F::averageif) && pairs.iter().any(|p| dims(&l[p.0]) != size)
            {
                return Err(VALUE);
            }
            let mut from = vals.map(|i| l[i].clone());
            if let Some(R(s, a)) = &mut from {
                // SUMIF takes the block of sums as big as the one it looks in.
                if matches!(f, F::sumif | F::averageif) {
                    a.r1 = (a.r0 + size.0 as u32 - 1).min(ROWS - 1);
                    a.c1 = (a.c0 + size.1 as u32 - 1).min(COLS - 1);
                }
                fresh(vm, *s, a, at.deep)?;
            }
            let (mut r, mut c) = (0, 0);
            for x in pairs.iter().map(|p| &l[p.0]).chain(&from) {
                let d = live(&vm.w, x);
                (r, c) = (r.max(d.0), c.max(d.1));
            }
            let (mut t, mut n, mut best) = (0.0, 0usize, None::<f64>);
            for i in 0..r.min(size.0) {
                for j in 0..c.min(size.1) {
                    if !rules
                        .iter()
                        .all(|(b, rule)| rule.fits(pick(&vm.w, &l[*b], i, j)))
                    {
                        continue;
                    }
                    match &from {
                        None => n += 1,
                        Some(x) => match pick(&vm.w, x, i, j) {
                            Val::Err(e) => return Err(*e),
                            v => {
                                if let Some(v) = plain(v) {
                                    t += v;
                                    n += 1;
                                    best = Some(best.map_or(v, |b| {
                                        if f == F::minifs { b.min(v) } else { b.max(v) }
                                    }));
                                }
                            }
                        },
                    }
                }
            }
            match f {
                F::countif | F::countifs => Val::Double(
                    n as f64
                        + if blank {
                            (size.0 * size.1) as f64 - (r.min(size.0) * c.min(size.1)) as f64
                        } else {
                            0.0
                        },
                ),
                F::sumif | F::sumifs => fine(t)?,
                F::maxifs | F::minifs => best.unwrap_or(0.0).into(),
                _ if n == 0 => return Err(DIV0),
                _ => fine(t / n as f64)?,
            }
        }
        F::and | F::or | F::xor => {
            let (mut n, mut yes) = (0, 0);
            for x in &l {
                if let V(v) = x {
                    // Other text does not count, not even that of a number.
                    let v = match v {
                        Val::Str(s) if s.eq_ignore_ascii_case("true") => true.into(),
                        Val::Str(s) if s.eq_ignore_ascii_case("false") => false.into(),
                        Val::Str(_) => continue,
                        v => v.clone(),
                    };
                    n += 1;
                    yes += truth(&v)? as usize;
                    continue;
                }
                if let R(s, a) = x {
                    fresh(vm, *s, a, at.deep)?;
                }
                let (r, c) = live(&vm.w, x);
                for i in 0..r {
                    for j in 0..c {
                        match pick(&vm.w, x, i, j) {
                            Val::Str(_) | Val::Empty => {}
                            v => {
                                n += 1;
                                yes += truth(v)? as usize;
                            }
                        }
                    }
                }
            }
            if n == 0 {
                return Err(VALUE);
            }
            match f {
                F::and => yes == n,
                F::or => yes > 0,
                _ => yes % 2 == 1,
            }
            .into()
        }
        F::concatenate | F::concat | F::textjoin => {
            let (seps, skip, from) = if f == F::textjoin {
                (
                    more::grab(vm, at, need(0)?)?
                        .v
                        .iter()
                        .map(text)
                        .collect::<R<Vec<_>>>()?,
                    truth(&val!(1))?,
                    2,
                )
            } else {
                (vec!["".into()], false, 0)
            };
            let mut o = String::new();
            let mut n = 0;
            for x in &l[from.min(l.len())..] {
                let x = if f == F::concatenate {
                    V(single(vm, at, x)?)
                } else {
                    x.clone()
                };
                if let R(s, a) = &x {
                    fresh(vm, *s, a, at.deep)?;
                }
                let (r, c) = live(&vm.w, &x);
                for i in 0..r {
                    for j in 0..c {
                        let t = self::text(pick(&vm.w, &x, i, j))?;
                        if skip && t.is_empty() {
                            continue;
                        }
                        if n > 0 && !seps.is_empty() {
                            o += &seps[(n - 1) % seps.len()];
                        }
                        n += 1;
                        o += &t;
                    }
                }
            }
            if o.chars().count() > 32767 {
                return Err(VALUE);
            }
            o.into()
        }
        F::vlookup | F::hlookup => {
            let (key, k, near) = (
                val!(0),
                num(&val!(2))? as i64,
                if has(3) {
                    truth(&val!(3))?
                } else {
                    l.len() < 4
                },
            );
            let x = need(1)?;
            let (r, c) = dims(x);
            if k < 1 {
                return Err(VALUE);
            }
            let k = k as usize - 1;
            if k >= if f == F::vlookup { c } else { r } {
                return Err(REF);
            }
            let line = match x {
                R(s, a) => R(
                    *s,
                    if f == F::vlookup {
                        Area { c1: a.c0, ..*a }
                    } else {
                        Area { r1: a.r0, ..*a }
                    },
                ),
                A(g) if f == F::vlookup => A(Rc::new(Grid {
                    rows: r,
                    cols: 1,
                    v: (0..r).map(|i| g.v[i * c].clone()).collect(),
                })),
                A(g) => A(Rc::new(Grid {
                    rows: 1,
                    cols: c,
                    v: g.v[..c].into(),
                })),
                _ => return Err(VALUE),
            };
            let i = self::find(vm, at, &key, &line, if near { 1 } else { 2 }, false)?;
            return cut(
                vm,
                at,
                x,
                if f == F::vlookup { (i, 1) } else { (k, 1) },
                if f == F::vlookup { (k, 1) } else { (i, 1) },
            );
        }
        F::match_ => {
            let (key, how) = (val!(0), num_or!(2, 1.0));
            Val::Double(
                self::find(
                    vm,
                    at,
                    &key,
                    need(1)?,
                    if how > 0.0 {
                        1
                    } else if how < 0.0 {
                        -1
                    } else {
                        2
                    },
                    false,
                )? as f64
                    + 1.0,
            )
        }
        F::xmatch => {
            let how = num_or!(2, 0.0) as i32;
            let key = val!(0);
            let reverse = num_or!(3, 1.0) == -1.0;
            let mode = match how {
                -1 => 1,
                1 => -1,
                2 => 2,
                _ => 0,
            };
            Val::Double(self::find(vm, at, &key, need(1)?, mode, reverse)? as f64 + 1.0)
        }
        F::xlookup => {
            let how = num_or!(4, 0.0) as i32;
            let key = val!(0);
            let reverse = num_or!(5, 1.0) == -1.0;
            let hit = self::find(
                vm,
                at,
                &key,
                need(1)?,
                match how {
                    -1 => 1,
                    1 => -1,
                    2 => 2,
                    _ => 0,
                },
                reverse,
            );
            let x = need(2)?;
            match hit {
                Ok(i) => {
                    let (r, c) = dims(x);
                    let down = dims(&l[1]).1 == 1;
                    return if down {
                        cut(vm, at, x, (i, 1), (0, c))
                    } else {
                        cut(vm, at, x, (0, r), (i, 1))
                    };
                }
                Err(NA) if has(3) => return Ok(l[3].clone()),
                Err(e) => return Err(e),
            }
        }
        F::lookup => {
            let key = val!(0);
            let i = self::find(vm, at, &key, need(1)?, 1, false)?;
            let x = l.get(2).unwrap_or(&l[1]);
            let (r, c) = dims(x);
            return if l.len() > 2 {
                if c == 1 {
                    cut(vm, at, x, (i, 1), (0, 1))
                } else {
                    cut(vm, at, x, (0, 1), (i, 1))
                }
            } else if r >= c {
                cut(vm, at, x, (i, 1), (c - 1, 1))
            } else {
                cut(vm, at, x, (r - 1, 1), (i, 1))
            };
        }
        F::index => {
            let mut x = need(0)?.clone();
            if let U(p) = &x {
                let (s, a) = *p.get(num_or!(3, 1.0) as usize - 1).ok_or(REF)?;
                x = R(s, a);
            }
            let (r, c) = dims(&x);
            let (mut i, mut j) = (num_or!(1, 0.0), num_or!(2, 0.0));
            if l.len() < 3 && r == 1 {
                (i, j) = (1.0, i);
            }
            if i < 0.0 || j < 0.0 {
                return Err(VALUE);
            }
            let (i, j) = (i as usize, j as usize);
            if i > r || j > c {
                return Err(REF);
            }
            return cut(
                vm,
                at,
                &x,
                if i == 0 { (0, r) } else { (i - 1, 1) },
                if j == 0 { (0, c) } else { (j - 1, 1) },
            );
        }
        F::offset => {
            let R(s, a) = *need(0)? else {
                return Err(VALUE);
            };
            let (r, c) = (
                a.r0 as f64 + num_or!(1, 0.0).trunc(),
                a.c0 as f64 + num_or!(2, 0.0).trunc(),
            );
            let (h, w) = (
                num_or!(3, a.rows() as f64).trunc(),
                num_or!(4, a.cols() as f64).trunc(),
            );
            if h == 0.0 || w == 0.0 {
                return Err(REF);
            }
            let (r, h) = if h < 0.0 { (r + h + 1.0, -h) } else { (r, h) };
            let (c, w) = if w < 0.0 { (c + w + 1.0, -w) } else { (c, w) };
            if r < 0.0 || c < 0.0 || r + h > ROWS as f64 || c + w > COLS as f64 {
                return Err(REF);
            }
            return Ok(R(
                s,
                Area {
                    r0: r as u32,
                    c0: c as u32,
                    r1: (r + h) as u32 - 1,
                    c1: (c + w) as u32 - 1,
                },
            ));
        }
        F::indirect => {
            let mut t = text(&val!(0))?;
            if l.len() > 1 && !truth(&val!(1))? {
                t = crate::excel::from_r1c1(&t, at.r, at.c).or(Err(REF))?.into();
            }
            let fx = parse(&t, &vm.w, at.book, at.sheet).ok_or(REF)?;
            return match eval(vm, &mut at.clone(), &fx) {
                Ok(x @ (R(..) | U(_))) => Ok(x),
                _ => Err(REF),
            };
        }
        F::row | F::column => {
            let R(_, a) = *need(0)? else {
                return Err(VALUE);
            };
            if at.arr && a.size() > 1 {
                return if f == F::row {
                    grid(
                        a.rows() as usize,
                        1,
                        (a.r0..=a.r1).map(|r| Val::Double(r as f64 + 1.0)).collect(),
                    )
                } else {
                    grid(
                        1,
                        a.cols() as usize,
                        (a.c0..=a.c1).map(|c| Val::Double(c as f64 + 1.0)).collect(),
                    )
                };
            }
            Val::Double(if f == F::row { a.r0 } else { a.c0 } as f64 + 1.0)
        }
        F::rows => Val::Double(dims(need(0)?).0 as f64),
        F::columns => Val::Double(dims(need(0)?).1 as f64),
        F::areas => Val::Double(match need(0)? {
            U(l) => l.len() as f64,
            _ => 1.0,
        }),
        F::transpose => {
            ready!(0);
            let (r, c) = dims(&l[0]);
            if r * c > 20_000_000 {
                return Err(NUM);
            }
            return grid(
                c,
                r,
                (0..c)
                    .flat_map(|j| (0..r).map(move |i| (i, j)))
                    .map(|(i, j)| pick(&vm.w, &l[0], i, j).clone())
                    .collect(),
            );
        }
        F::mmult => {
            ready!(0);
            ready!(1);
            let ((r, k), (k2, c)) = (dims(&l[0]), dims(need(1)?));
            if k != k2 || r * c * k > 100_000_000 {
                return Err(VALUE);
            }
            let mut o = vec![];
            for i in 0..r {
                for j in 0..c {
                    let mut t = 0.0;
                    for m in 0..k {
                        t += plain(pick(&vm.w, &l[0], i, m)).ok_or(VALUE)?
                            * plain(pick(&vm.w, &l[1], m, j)).ok_or(VALUE)?;
                    }
                    o.push(Val::Double(t));
                }
            }
            return grid(r, c, o);
        }
        F::sequence => {
            let (r, c, a, s) = (
                num_or!(0, 1.0) as usize,
                num_or!(1, 1.0) as usize,
                num_or!(2, 1.0),
                num_or!(3, 1.0),
            );
            if num_or!(0, 1.0) < 0.0 || num_or!(1, 1.0) < 0.0 || r.saturating_mul(c) > 5_000_000 {
                return Err(VALUE);
            }
            if r == 0 || c == 0 {
                return Err(2050);
            }
            return grid(
                r,
                c,
                (0..r * c).map(|i| Val::Double(a + s * i as f64)).collect(),
            );
        }
        F::npv | F::irr => {
            if f == F::irr {
                let v = numbers(vm, at, &l[..1])?;
                let mut r = num_or!(1, 0.1);
                for _ in 0..100 {
                    let (mut y, mut d) = (0.0, 0.0);
                    for (i, x) in v.iter().enumerate() {
                        let p = (1.0 + r).powi(i as i32);
                        y += x / p;
                        d -= i as f64 * x / (p * (1.0 + r));
                    }
                    let next = r - y / d;
                    if !next.is_finite() || next <= -1.0 {
                        break;
                    }
                    if (next - r).abs() < 1e-12 {
                        return Ok(V(next.into()));
                    }
                    r = next;
                }
                return more::rate(num_or!(1, 0.1), |r| {
                    v.iter()
                        .enumerate()
                        .map(|(i, x)| x / (1.0 + r).powi(i as i32))
                        .sum()
                })
                .and_then(fine)
                .map(V);
            }
            let r = num(&val!(0))?;
            let v = numbers(vm, at, &l[1..])?;
            fine(
                v.iter()
                    .enumerate()
                    .map(|(i, x)| x / (1.0 + r).powi(i as i32 + 1))
                    .sum(),
            )?
        }
        F::networkdays | F::workday => {
            let off = if has(2) {
                numbers(vm, at, &l[2..3])?
            } else {
                vec![]
            };
            let (a, b) = (num(&val!(0))?.floor(), num(&val!(1))?.trunc());
            if f == F::workday {
                let (mut d, mut left) = (a, b.abs());
                if left > 1e6 {
                    return Err(NUM);
                }
                while left > 0.0 {
                    d += b.signum();
                    left -= work_day(d, &off) as u8 as f64;
                }
                return Ok(V(d.into()));
            }
            if (a - b).abs() > 3e6 {
                return Err(NUM);
            }
            let n = (a.min(b) as i64..=a.max(b) as i64)
                .filter(|d| work_day(*d as f64, &off))
                .count() as f64;
            Val::Double(if a > b { -n } else { n })
        }
        _ => return more::apply(vm, at, f, l),
    }))
}
/// A part of a block: rows and columns, each as first and how many.
pub fn cut(vm: &mut Vm, at: &At, x: &X, r: (usize, usize), c: (usize, usize)) -> R<X> {
    Ok(match x {
        R(s, a) => R(
            *s,
            Area {
                r0: a.r0 + r.0 as u32,
                r1: a.r0 + (r.0 + r.1) as u32 - 1,
                c0: a.c0 + c.0 as u32,
                c1: a.c0 + (c.0 + c.1) as u32 - 1,
            },
        ),
        V(_) | A(_) => {
            let v: Vec<Val> = (r.0..r.0 + r.1)
                .flat_map(|i| (c.0..c.0 + c.1).map(move |j| (i, j)))
                .map(|(i, j)| pick(&vm.w, x, i, j).clone())
                .collect();
            if v.len() == 1 {
                V(single(vm, at, &V(v[0].clone()))?)
            } else {
                grid(r.1, c.1, v)?
            }
        }
        U(_) | L(_) => return Err(REF),
    })
}

/// Functions of single values.
fn scalar(vm: &mut Vm, f: F, a: &[Val]) -> R<Val> {
    if !matches!(
        f,
        F::isblank
            | F::isnumber
            | F::istext
            | F::isnontext
            | F::islogical
            | F::type_
            | F::valuetotext
    ) && let Some(Val::Err(e)) = a.iter().find(|v| matches!(v, Val::Err(_)))
    {
        return Err(*e);
    }
    let has = |i: usize| a.get(i).is_some_and(|v| !matches!(v, Val::Missing));
    let n = |i: usize| num(a.get(i).ok_or(VALUE)?);
    let or = |i: usize, d: f64| if has(i) { num(&a[i]) } else { Ok(d) };
    let t = |i: usize| self::text(a.get(i).ok_or(VALUE)?);
    let chars = |i: usize| Ok::<Vec<char>, i32>(t(i)?.chars().collect());
    let str = |c: &[char]| Val::from(c.iter().collect::<String>());
    fine(match f {
        F::abs => n(0)?.abs(),
        F::int => n(0)?.floor(),
        F::round => round_to(n(0)?, or(1, 0.0)? as i32),
        F::roundup | F::rounddown | F::trunc => {
            let (x, d) = (n(0)?, or(1, 0.0)?.trunc() as i32);
            let k = 10f64.powi(d.clamp(-300, 300));
            // Digits past the 15th are noise.
            let y = x.abs() * k;
            let y = if (y - y.round()).abs() <= y * 1e-15 * 4.0 {
                y.round()
            } else if f == F::roundup {
                y.ceil()
            } else {
                y.floor()
            };
            (y / k).copysign(x)
        }
        F::mround => {
            let (x, m) = (n(0)?, n(1)?);
            if x * m < 0.0 {
                return Err(NUM);
            }
            if m == 0.0 { 0.0 } else { (x / m).round() * m }
        }
        F::ceiling | F::floor | F::ceiling_math | F::floor_math => {
            let x = n(0)?;
            let m = or(1, 1.0)?;
            if m == 0.0 {
                return if f == F::floor && x != 0.0 {
                    Err(DIV0)
                } else {
                    Ok(0.0.into())
                };
            }
            let math = matches!(f, F::ceiling_math | F::floor_math);
            if !math && x > 0.0 && m < 0.0 {
                return Err(NUM);
            }
            let m = if math { m.abs() } else { m };
            let q = x / m;
            let q = if (q - q.round()).abs() < 1e-12 * q.abs().max(1.0) {
                q.round()
            } else {
                q
            };
            // The third argument of the MATH ones: away from zero, or towards it.
            let turn = math && x < 0.0 && or(2, 0.0)? != 0.0;
            let up = matches!(f, F::ceiling | F::ceiling_math) != turn;
            m * if up { q.ceil() } else { q.floor() }
        }
        F::mod_ => {
            let (x, y) = (n(0)?, n(1)?);
            if y == 0.0 {
                return Err(DIV0);
            }
            let r = x - y * (x / y).floor();
            if (r - y).abs() < 1e-13 * y.abs() {
                0.0
            } else {
                r
            }
        }
        F::power => return bin('^', &Val::Double(n(0)?), &Val::Double(n(1)?)),
        F::sqrt => n(0)?.sqrt(),
        F::exp => n(0)?.exp(),
        F::ln => {
            if n(0)? > 0.0 {
                n(0)?.ln()
            } else {
                return Err(NUM);
            }
        }
        F::log => {
            if n(0)? > 0.0 && or(1, 10.0)? > 0.0 {
                let b = or(1, 10.0)?;
                if b == 10.0 {
                    n(0)?.log10()
                } else {
                    n(0)?.ln() / b.ln()
                }
            } else {
                return Err(NUM);
            }
        }
        F::log10 => {
            if n(0)? > 0.0 {
                n(0)?.log10()
            } else {
                return Err(NUM);
            }
        }
        F::pi => std::f64::consts::PI,
        F::sin => n(0)?.sin(),
        F::cos => n(0)?.cos(),
        F::tan => n(0)?.tan(),
        F::asin => n(0)?.asin(),
        F::acos => n(0)?.acos(),
        F::atan => n(0)?.atan(),
        F::atan2 => {
            if n(0)? == 0.0 && n(1)? == 0.0 {
                return Err(DIV0);
            } else {
                n(1)?.atan2(n(0)?)
            }
        }
        F::sinh => n(0)?.sinh(),
        F::cosh => n(0)?.cosh(),
        F::tanh => n(0)?.tanh(),
        F::degrees => n(0)?.to_degrees(),
        F::radians => n(0)?.to_radians(),
        F::sign => {
            let x = n(0)?;
            if x == 0.0 { 0.0 } else { x.signum() }
        }
        F::even => {
            let x = n(0)?;
            ((x.abs() / 2.0).ceil() * 2.0).copysign(x)
        }
        F::odd => {
            let x = n(0)?;
            let y = x.abs().ceil();
            let y = if y % 2.0 == 0.0 { y + 1.0 } else { y };
            if x < 0.0 { -y } else { y }
        }
        F::fact => {
            let x = n(0)?.trunc();
            if x < 0.0 {
                return Err(NUM);
            }
            (2..=x.min(171.0) as u32).map(|i| i as f64).product()
        }
        F::combin | F::permut => {
            let (x, k) = (n(0)?.trunc(), n(1)?.trunc());
            if x < 0.0 || k < 0.0 || k > x || k > 1e6 {
                return Err(NUM);
            }
            if f == F::permut {
                (0..k as u32).map(|i| x - i as f64).product()
            } else {
                let k = k.min(x - k);
                (1..=k as u32)
                    .fold(1.0, |a, i| a * (x - k + i as f64) / i as f64)
                    .round()
            }
        }
        F::quotient => {
            if n(1)? == 0.0 {
                return Err(DIV0);
            } else {
                (n(0)? / n(1)?).trunc()
            }
        }
        F::rand => vm.random(),
        F::randbetween => {
            let (lo, hi) = (n(0)?.ceil(), n(1)?.floor());
            if hi < lo {
                return Err(NUM);
            }
            lo + (vm.random() * (hi - lo + 1.0)).floor()
        }
        F::bitand | F::bitor | F::bitxor => {
            let (x, y) = (n(0)?, n(1)?);
            if [x, y]
                .iter()
                .any(|x| *x < 0.0 || x.fract() != 0.0 || *x >= 281474976710656.0)
            {
                return Err(NUM);
            }
            let (x, y) = (x as u64, y as u64);
            (match f {
                F::bitand => x & y,
                F::bitor => x | y,
                _ => x ^ y,
            }) as f64
        }
        F::bin2dec | F::hex2dec => {
            let s = t(0)?;
            if s.len() > 10 {
                return Err(NUM);
            }
            let v = i64::from_str_radix(
                if s.is_empty() { "0" } else { &s },
                if f == F::bin2dec { 2 } else { 16 },
            )
            .or(Err(NUM))?;
            let top = if f == F::bin2dec { 1i64 << 9 } else { 1 << 39 };
            if v >= top * 2 {
                return Err(NUM);
            }
            (if v >= top { v - top * 2 } else { v }) as f64
        }
        F::dec2bin | F::dec2hex => {
            let v = n(0)?.trunc() as i64;
            let w = or(1, 0.0)? as usize;
            let (lo, hi) = if f == F::dec2bin {
                (-512, 511)
            } else {
                (-(1 << 39), (1 << 39) - 1)
            };
            if !(lo..=hi).contains(&v) || w > 10 {
                return Err(NUM);
            }
            let s = if f == F::dec2bin {
                format!("{:0w$b}", v & 0x3FF)
            } else {
                format!("{:0w$X}", v & 0xFF_FFFF_FFFF)
            };
            return if has(1) && v >= 0 && s.len() > w {
                Err(NUM)
            } else {
                Ok(s.into())
            };
        }
        F::norm_s_dist | F::normsdist => {
            let x = n(0)?;
            if f == F::norm_s_dist && !truth(a.get(1).ok_or(VALUE)?)? {
                (-x * x / 2.0).exp() / (2.0 * std::f64::consts::PI).sqrt()
            } else {
                bell(x)
            }
        }
        F::norm_dist => {
            let (m, s) = (n(1)?, n(2)?);
            if s <= 0.0 {
                return Err(NUM);
            }
            let x = (n(0)? - m) / s;
            if truth(&a[3.min(a.len() - 1)])? {
                bell(x)
            } else {
                (-x * x / 2.0).exp() / (s * (2.0 * std::f64::consts::PI).sqrt())
            }
        }
        F::norm_s_inv | F::normsinv => {
            let p = n(0)?;
            if p <= 0.0 || p >= 1.0 {
                return Err(NUM);
            }
            let (mut lo, mut hi) = (-40.0, 40.0);
            for _ in 0..200 {
                let m = (lo + hi) / 2.0;
                if bell(m) < p { lo = m } else { hi = m }
            }
            (lo + hi) / 2.0
        }

        F::len => t(0)?.encode_utf16().count() as f64,
        F::left | F::right => {
            let (c, k) = (chars(0)?, or(1, 1.0)?);
            if k < 0.0 {
                return Err(VALUE);
            }
            let k = (k as usize).min(c.len());
            return Ok(str(if f == F::left {
                &c[..k]
            } else {
                &c[c.len() - k..]
            }));
        }
        F::mid => {
            let (c, from, k) = (chars(0)?, n(1)?, n(2)?);
            if from < 1.0 || k < 0.0 {
                return Err(VALUE);
            }
            let from = (from as usize - 1).min(c.len());
            return Ok(str(&c[from..from.saturating_add(k as usize).min(c.len())]));
        }
        F::upper => return Ok(t(0)?.to_uppercase().into()),
        F::lower => return Ok(t(0)?.to_lowercase().into()),
        F::proper => return Ok(self::proper(&t(0)?, |c| c.is_alphabetic()).into()),
        F::trim => {
            return Ok(t(0)?
                .split(' ')
                .filter(|w| !w.is_empty())
                .collect::<Vec<_>>()
                .join(" ")
                .into());
        }
        F::clean => {
            return Ok(t(0)?
                .chars()
                .filter(|c| *c as u32 >= 32)
                .collect::<String>()
                .into());
        }
        F::text => {
            let code = t(1)?;
            let v = match &a[0] {
                Val::Str(s) => num(&a[0]).map_or(Val::Str(s.clone()), Val::Double),
                Val::Empty => 0.0.into(),
                v => v.clone(),
            };
            return Ok(if code.is_empty() {
                "".into()
            } else {
                format::show(&v, &code, false).into()
            });
        }
        F::value => {
            return if let Val::Bool(_) = a[0] {
                Err(VALUE)
            } else {
                fine(n(0)?)
            };
        }
        F::numbervalue => {
            let (d, g) = (
                if has(1) { t(1)? } else { ".".into() },
                if has(2) { t(2)? } else { ",".into() },
            );
            let s: String = t(0)?
                .chars()
                .filter(|c| !c.is_whitespace() && !g.contains(*c))
                .collect::<String>()
                .replace(&*d, ".");
            let k = s.chars().rev().take_while(|c| *c == '%').count();
            s.trim_end_matches('%').parse::<f64>().or(if s.is_empty() {
                Ok(0.0)
            } else {
                Err(VALUE)
            })? / 100f64.powi(k as i32)
        }
        F::find | F::search => {
            let (x, s, from) = (chars(0)?, chars(1)?, or(2, 1.0)?);
            if from < 1.0 || from as usize > s.len() + 1 {
                return Err(VALUE);
            }
            let from = from as usize - 1;
            if f == F::search {
                let low = |c: &[char]| {
                    c.iter()
                        .flat_map(|c| c.to_lowercase())
                        .collect::<Vec<char>>()
                };
                let (x, s) = (low(&x), low(&s));
                let p: String = x.iter().collect();
                if p.contains(['*', '?', '~']) {
                    let p = p + "*";
                    let i = (from..=s.len())
                        .find(|i| wild(&s[*i..].iter().collect::<String>(), &p))
                        .ok_or(VALUE)?;
                    return Ok(Val::Double(i as f64 + 1.0));
                }
                (from..=s.len())
                    .find(|i| s[*i..].starts_with(&x))
                    .ok_or(VALUE)? as f64
                    + 1.0
            } else {
                (from..=s.len())
                    .find(|i| s[*i..].starts_with(&x))
                    .ok_or(VALUE)? as f64
                    + 1.0
            }
        }
        F::substitute => {
            let (s, x, y) = (t(0)?, t(1)?, t(2)?);
            if x.is_empty() {
                return Ok(Val::Str(s));
            }
            if !has(3) {
                return Ok(s.replace(&*x, &y).into());
            }
            let k = n(3)? as usize;
            if k < 1 {
                return Err(VALUE);
            }
            return Ok(match s.match_indices(&*x).nth(k - 1) {
                Some((i, _)) => format!("{}{y}{}", &s[..i], &s[i + x.len()..]).into(),
                None => Val::Str(s),
            });
        }
        F::replace => {
            let (c, from, k) = (chars(0)?, n(1)?, n(2)?);
            if from < 1.0 || k < 0.0 {
                return Err(VALUE);
            }
            let i = (from as usize - 1).min(c.len());
            let j = (i + k as usize).min(c.len());
            return Ok(format!(
                "{}{}{}",
                c[..i].iter().collect::<String>(),
                t(3)?,
                c[j..].iter().collect::<String>()
            )
            .into());
        }
        F::rept => {
            let k = n(1)?;
            let s = t(0)?;
            if k < 0.0 || k * s.len() as f64 > 32767.0 {
                return Err(VALUE);
            }
            return Ok(s.repeat(k as usize).into());
        }
        F::exact => return Ok((t(0)? == t(1)?).into()),
        F::char => {
            let k = n(0)?;
            if !(1.0..256.0).contains(&k) {
                return Err(VALUE);
            }
            return Ok(crate::vba::ansi(k as u8).to_string().into());
        }
        F::code => crate::vba::to_ansi(t(0)?.chars().next().ok_or(VALUE)?) as f64,
        F::unichar => {
            return char::from_u32(n(0)? as u32)
                .filter(|c| *c != '\0')
                .map(|c| c.to_string().into())
                .ok_or(VALUE);
        }
        F::unicode => t(0)?.chars().next().ok_or(VALUE)? as u32 as f64,
        F::t => {
            return Ok(match &a[0] {
                Val::Str(s) => Val::Str(s.clone()),
                _ => "".into(),
            });
        }
        F::n => match &a[0] {
            Val::Str(_) => 0.0,
            v => num(v)?,
        },
        F::dollar | F::fixed => {
            let d = or(1, 2.0)? as i32;
            let x = round_to(n(0)?, d);
            let zeros = if d > 0 {
                format!(".{}", "0".repeat(d.min(30) as usize))
            } else {
                String::new()
            };
            let plain = f == F::fixed && has(2) && truth(&a[2])?;
            let code = if f == F::dollar {
                format!("$#,##0{zeros}_);($#,##0{zeros})")
            } else if plain {
                format!("0{zeros}")
            } else {
                format!("#,##0{zeros}")
            };
            return Ok(format::show(&Val::Double(x), &code, false)
                .trim_end()
                .to_string()
                .into());
        }
        F::not => return Ok((!truth(a.first().ok_or(VALUE)?)?).into()),
        F::true_ => return Ok(true.into()),
        F::false_ => return Ok(false.into()),
        F::na => return Err(NA),
        F::isblank => return Ok(matches!(a.first(), Some(Val::Empty)).into()),
        F::isnumber => return Ok(a.first().is_some_and(|v| plain(v).is_some()).into()),
        F::istext => return Ok(matches!(a.first(), Some(Val::Str(_))).into()),
        F::isnontext => return Ok((!matches!(a.first(), Some(Val::Str(_)))).into()),
        F::islogical => return Ok(matches!(a.first(), Some(Val::Bool(_))).into()),
        F::iseven | F::isodd => {
            return Ok(((n(0)?.trunc() % 2.0 == 0.0) == (f == F::iseven)).into());
        }
        F::type_ => match a.first() {
            Some(Val::Str(_)) => 2.0,
            Some(Val::Bool(_)) => 4.0,
            Some(Val::Err(_)) => 16.0,
            _ => 1.0,
        },

        F::date => {
            let y = n(0)?.trunc();
            let d = serial(
                if y < 1900.0 { y + 1900.0 } else { y } as i32,
                n(1)?.trunc() as i32,
                n(2)?.trunc() as i32,
            );
            if d < 0.0 {
                return Err(NUM);
            }
            d
        }
        F::time => ((n(0)?.trunc() * 3600.0 + n(1)?.trunc() * 60.0 + n(2)?.trunc()) / 86400.0)
            .rem_euclid(1.0),
        F::today => vm.now().floor(),
        F::now => vm.now(),
        F::year | F::month | F::day | F::hour | F::minute | F::second => {
            let d = n(0)?;
            if d < 0.0 {
                return Err(NUM);
            }
            let ((y, m, dd), (h, mi, s)) = (
                ymd(if matches!(f, F::year | F::month | F::day) {
                    d
                } else {
                    0.0
                }),
                format::hms(d),
            );
            match f {
                F::year => y as f64,
                F::month => m as f64,
                F::day => dd as f64,
                F::hour => h as f64,
                F::minute => mi as f64,
                _ => s as f64,
            }
        }
        F::weekday => {
            let (d, k) = (format::weekday(n(0)?), or(1, 1.0)? as i32);
            let first = match k {
                1 | 17 => 1,
                2 | 11 => 2,
                3 => return Ok(Val::Double((d + 5) as f64 % 7.0)),
                12..=16 => k - 9,
                _ => return Err(NUM),
            };
            ((d - first).rem_euclid(7) + 1) as f64
        }
        F::weeknum | F::isoweeknum => {
            let d = n(0)?.floor();
            let k = if f == F::isoweeknum {
                21
            } else {
                or(1, 1.0)? as i32
            };
            if k == 21 {
                let thursday = d + 4.0 - ((format::weekday(d) + 5) % 7 + 1) as f64;
                return Ok(Val::Double(
                    ((thursday - serial(ymd(thursday).0, 1, 1)) / 7.0).floor() + 1.0,
                ));
            }
            let first = match k {
                1 | 17 => 1,
                2 | 11 => 2,
                12..=16 => k - 9,
                _ => return Err(NUM),
            };
            let jan = serial(ymd(d).0, 1, 1);
            ((d - jan + (format::weekday(jan) - first).rem_euclid(7) as f64) / 7.0).floor() + 1.0
        }
        F::edate => months(n(0)?.floor(), n(1)?.trunc() as i32),
        F::eomonth => {
            let (y, m, _) = ymd(n(0)?);
            serial(y, m as i32 + n(1)?.trunc() as i32 + 1, 0)
        }
        F::datevalue => format::read_date(&t(0)?).ok_or(VALUE)?.floor(),
        F::timevalue => format::read_date(&t(0)?).ok_or(VALUE)?.rem_euclid(1.0),
        F::days => n(0)?.floor() - n(1)?.floor(),
        F::datedif => {
            let (x, y) = (n(0)?.floor(), n(1)?.floor());
            if x > y {
                return Err(NUM);
            }
            let ((y0, m0, d0), (y1, m1, d1)) = (ymd(x), ymd(y));
            let whole = (y1 - y0) * 12 + m1 as i32 - m0 as i32 - (d1 < d0) as i32;
            match &t(2)?.to_lowercase()[..] {
                "d" => y - x,
                "m" => whole as f64,
                "y" => (whole / 12) as f64,
                "ym" => (whole % 12) as f64,
                "md" => {
                    if d1 >= d0 {
                        (d1 - d0) as f64
                    } else {
                        y - serial(y1, m1 as i32 - 1, d0 as i32)
                    }
                }
                "yd" => months(y, -(whole / 12 * 12)) - x,
                _ => return Err(NUM),
            }
        }
        F::days360 | F::yearfrac => {
            let (mut x, mut y) = (n(0)?.floor(), n(1)?.floor());
            let k = if f == F::yearfrac {
                or(2, 0.0)? as i32
            } else if has(2) && truth(&a[2])? {
                4
            } else {
                0
            };
            if f == F::yearfrac && x > y {
                std::mem::swap(&mut x, &mut y);
            }
            let ((y0, m0, mut d0), (y1, m1, mut d1)) = (ymd(x), ymd(y));
            let last = |n: f64| ymd(n + 1.0).2 == 1;
            match k {
                1 => {
                    let years = y1 - y0 + 1;
                    let len = if years == 1 || years == 2 && (m1, d1) <= (m0, d0) {
                        let leap = (y0..=y1).any(|y| {
                            let d = serial(y, 2, 29);
                            ymd(d).1 == 2
                                && d >= x
                                && d <= y as f64 * 0.0
                                    + n(1).unwrap_or(0.0).max(n(0).unwrap_or(0.0))
                        });
                        if years == 1 && ymd(serial(y0, 2, 29)).1 == 2 || leap {
                            366.0
                        } else {
                            365.0
                        }
                    } else {
                        (serial(y1 + 1, 1, 1) - serial(y0, 1, 1)) / years as f64
                    };
                    return fine((y - x) / len);
                }
                2 => return fine((y - x) / 360.0),
                3 => return fine((y - x) / 365.0),
                4 => (d0, d1) = (d0.min(30), d1.min(30)),
                _ => {
                    if f == F::yearfrac && m0 == 2 && last(x) && m1 == 2 && last(y) {
                        d1 = 30;
                    }
                    if d0 == 31 || m0 == 2 && last(x) {
                        d0 = 30;
                    }
                    if d1 == 31 && d0 == 30 {
                        d1 = 30;
                    }
                }
            }
            let d = ((y1 - y0) * 360 + (m1 as i32 - m0 as i32) * 30 + d1 as i32 - d0 as i32) as f64;
            if f == F::yearfrac { d / 360.0 } else { d }
        }
        F::address => {
            let (r, c, k) = (n(0)?, n(1)?, or(2, 1.0)? as i32);
            if !(1.0..=ROWS as f64).contains(&r) || !(1.0..=COLS as f64).contains(&c) {
                return Err(VALUE);
            }
            let s = if has(3) && !truth(&a[3])? {
                let p = |ch: char, v: f64, abs: bool| {
                    if abs {
                        format!("{ch}{v}")
                    } else {
                        format!("{ch}[{v}]")
                    }
                };
                p('R', r, k <= 2) + &p('C', c, k == 1 || k == 3)
            } else {
                format!(
                    "{}{}{}{}",
                    if k == 1 || k == 3 { "$" } else { "" },
                    crate::book::col_name(c as u32 - 1),
                    if k <= 2 { "$" } else { "" },
                    r
                )
            };
            return Ok(if has(4) {
                format!("{}!{s}", crate::book::quoted(&t(4)?))
            } else {
                s
            }
            .into());
        }

        F::pmt | F::pv | F::fv | F::nper | F::ipmt | F::ppmt => {
            // All of them solve: pv*(1+r)^n + pmt*(1+r*type)*((1+r)^n-1)/r + fv = 0
            let r = n(0)?;
            let pay = |r: f64, k: f64, p: f64, fu: f64, ty: f64| {
                if r == 0.0 {
                    -(p + fu) / k
                } else {
                    let g = (1.0 + r).powf(k);
                    -(p * g + fu) * r / ((1.0 + r * ty) * (g - 1.0))
                }
            };
            let later = |r: f64, k: f64, m: f64, p: f64, ty: f64| {
                if r == 0.0 {
                    -(p + m * k)
                } else {
                    let g = (1.0 + r).powf(k);
                    -(p * g + m * (1.0 + r * ty) * (g - 1.0) / r)
                }
            };
            match f {
                F::pmt => pay(r, n(1)?, n(2)?, or(3, 0.0)?, or(4, 0.0)?),
                F::fv => later(r, n(1)?, or(2, 0.0)?, or(3, 0.0)?, or(4, 0.0)?),
                F::pv => {
                    let (k, m, fu, ty) = (n(1)?, or(2, 0.0)?, or(3, 0.0)?, or(4, 0.0)?);
                    if r == 0.0 {
                        -(fu + m * k)
                    } else {
                        let g = (1.0 + r).powf(k);
                        -(fu + m * (1.0 + r * ty) * (g - 1.0) / r) / g
                    }
                }
                F::nper => {
                    let (m, p, fu, ty) = (n(1)?, n(2)?, or(3, 0.0)?, or(4, 0.0)?);
                    if r == 0.0 {
                        -(p + fu) / m
                    } else {
                        let z = m * (1.0 + r * ty) / r;
                        ((z - fu) / (p + z)).ln() / (1.0 + r).ln()
                    }
                }
                _ => {
                    let (per, k, p, fu, ty) = (n(1)?, n(2)?, n(3)?, or(4, 0.0)?, or(5, 0.0)?);
                    if per < 1.0 || per > k {
                        return Err(NUM);
                    }
                    let m = pay(r, k, p, fu, ty);
                    let mut i = if ty == 1.0 && per == 1.0 {
                        0.0
                    } else {
                        later(r, per - 1.0, m, p, ty) * r
                    };
                    if ty == 1.0 && per > 1.0 {
                        i = (later(r, per - 2.0, m, p, 1.0) - m) * r;
                    }
                    if f == F::ipmt { i } else { m - i }
                }
            }
        }
        F::rate => {
            let (k, m, p, fu, ty) = (n(0)?, n(1)?, n(2)?, or(3, 0.0)?, or(4, 0.0)?);
            let y = |r: f64| {
                if r.abs() < 1e-12 {
                    p + m * k + fu
                } else {
                    let g = (1.0 + r).powf(k);
                    p * g + m * (1.0 + r * ty) * (g - 1.0) / r + fu
                }
            };
            let (mut a0, mut a1) = (or(5, 0.1)?, or(5, 0.1)? * 1.1 + 0.001);
            for _ in 0..200 {
                let (y0, y1) = (y(a0), y(a1));
                if y1 == y0 {
                    break;
                }
                let next = a1 - y1 * (a1 - a0) / (y1 - y0);
                (a0, a1) = (a1, next);
                if (a1 - a0).abs() < 1e-13 {
                    break;
                }
            }
            if y(a1).abs() < 1e-5 {
                a1
            } else {
                return Err(NUM);
            }
        }
        F::sln => {
            if n(2)? == 0.0 {
                return Err(DIV0);
            } else {
                (n(0)? - n(1)?) / n(2)?
            }
        }
        _ => return more::scalar(vm, f, a),
    })
}
/// The area under the bell curve up to x.
pub fn bell(x: f64) -> f64 {
    let z = x.abs() / std::f64::consts::SQRT_2;
    let tail = if z < 3.0 {
        // A series that is exact enough near the middle.
        let (mut t, mut s, mut n) = (z, z, 0.0);
        while f64::abs(t) > 1e-17 && n < 200.0 {
            n += 1.0;
            t *= -z * z / n;
            s += t / (2.0 * n + 1.0);
        }
        1.0 - 2.0 / std::f64::consts::PI.sqrt() * s
    } else {
        let mut d = 0.0;
        for k in (1..60).rev() {
            d = k as f64 / 2.0 / (z + d);
        }
        (-z * z).exp() / std::f64::consts::PI.sqrt() / (z + d)
    };
    if x > 0.0 {
        1.0 - tail / 2.0
    } else {
        tail / 2.0
    }
}
/// Each Word With A Capital.
pub fn proper(s: &str, letter: impl Fn(char) -> bool) -> String {
    let mut inside = false;
    s.chars()
        .flat_map(|c| {
            let up = !inside && c.is_alphabetic();
            inside = letter(c);
            if up {
                c.to_uppercase().collect::<Vec<_>>()
            } else {
                c.to_lowercase().collect()
            }
        })
        .collect()
}

/// A value of a macro as formulas take it.
pub fn from_val(v: Val) -> X {
    match v {
        Val::Arr(a) => {
            let (rows, cols) = match a.dims[..] {
                [(x, y)] => (1, (y - x + 1) as usize),
                [(x, y), (p, q)] => ((y - x + 1) as usize, (q - p + 1) as usize),
                _ => (0, 0),
            };
            let get = |r: usize, c: usize| match a.items.get(if a.dims.len() == 1 {
                c
            } else {
                r + c * rows
            }) {
                Some(v) => tidy(v.clone()),
                None => Val::Empty,
            };
            A(Rc::new(Grid {
                rows,
                cols,
                v: (0..rows)
                    .flat_map(|r| (0..cols).map(move |c| (r, c)))
                    .map(|(r, c)| get(r, c))
                    .collect(),
            }))
        }
        Val::Obj(crate::run::Obj::Range(r)) => {
            if r.areas.len() == 1 {
                R(r.sheet, r.areas[0])
            } else {
                U(Rc::new(r.areas.iter().map(|a| (r.sheet, *a)).collect()))
            }
        }
        v => V(tidy(v)),
    }
}
/// Dates and whole numbers are plain numbers on a sheet.
pub fn tidy(v: Val) -> Val {
    match v {
        Val::Double(_)
        | Val::Str(_)
        | Val::Bool(_)
        | Val::Err(_)
        | Val::Empty
        | Val::Missing
        | Val::Obj(_) => v,
        Val::Null => Val::Empty,
        v => v.num().map_or(Val::Empty, Val::Double),
    }
}
/// The other way. `obj`: blocks of cells stay objects.
pub fn to_val(vm: &mut Vm, at: &At, x: X, obj: bool) -> R<Val> {
    Ok(match x {
        V(v) => v,
        A(g) if g.rows == 1 => Val::array(g.v.clone(), 1),
        A(g) => Val::grid(
            g.rows,
            g.cols,
            (0..g.cols)
                .flat_map(|c| (0..g.rows).map(move |r| (r, c)))
                .map(|(r, c)| g.v[r * g.cols + c].clone())
                .collect(),
        ),
        R(s, a) if obj => Val::Obj(crate::run::Obj::Range(Rc::new(crate::run::Rng {
            sheet: s,
            areas: vec![a],
            by: 'c',
        }))),
        U(l) if obj && !l.is_empty() => {
            Val::Obj(crate::run::Obj::Range(Rc::new(crate::run::Rng {
                sheet: l[0].0,
                areas: l.iter().map(|x| x.1).collect(),
                by: 'c',
            })))
        }
        x => single(vm, at, &x)?,
    })
}
