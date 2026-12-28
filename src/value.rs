//! The values of VBA: types, conversions, comparing and arithmetic, with the overflows and errors it has.

use crate::run::Obj;
use std::cmp::Ordering;
use std::rc::Rc;

#[derive(Clone, Debug, Default)]
pub enum Val {
    #[default]
    Empty,
    Null,
    /// An argument that was left out.
    Missing,
    Bool(bool),
    Byte(u8),
    Int(i16),
    Long(i32),
    Big(i64),
    Single(f32),
    Double(f64),
    /// In ten-thousandths.
    Money(i64),
    Date(f64),
    Str(Rc<str>),
    /// An error value of a cell, such as 2042 for #N/A.
    Err(i32),
    Arr(Rc<Array>),
    Rec(Rc<Record>),
    Obj(Obj),
}
use Val::*;

#[derive(Clone, Debug, PartialEq)]
pub enum Type {
    Variant,
    Bool,
    Byte,
    Int,
    Long,
    Big,
    Single,
    Double,
    Money,
    Date,
    Str,
    /// String * N
    Fixed(usize),
    Obj,
    Rec(usize),
    Arr(Box<Type>),
}

#[derive(Clone, Debug)]
pub struct Array {
    /// First and last index of each dimension; empty before ReDim.
    pub dims: Vec<(i32, i32)>,
    /// The first dimension runs fastest, as in VBA.
    pub items: Vec<Val>,
    pub ty: Type,
    /// Made with fixed bounds.
    pub fixed: bool,
}
#[derive(Clone, Debug)]
pub struct Record {
    pub ty: usize,
    pub names: Rc<Vec<Rc<str>>>,
    pub vals: Vec<Val>,
}

/// An error of VBA: number and text.
#[derive(Debug, Clone)]
pub struct Fault(pub Box<(i32, String)>);
pub type Res<T> = Result<T, Fault>;

pub fn fault(n: i32) -> Fault {
    let t = match n {
        3 => "Return without GoSub",
        5 => "Invalid procedure call or argument",
        6 => "Overflow",
        9 => "Subscript out of range",
        10 => "This array is fixed or temporarily locked",
        11 => "Division by zero",
        13 => "Type mismatch",
        20 => "Resume without error",
        28 => "Out of stack space",
        52 => "Bad file name or number",
        53 => "File not found",
        55 => "File already open",
        58 => "File already exists",
        62 => "Input past end of file",
        70 => "Permission denied",
        76 => "Path not found",
        91 => "Object variable or With block variable not set",
        92 => "For loop not initialized",
        94 => "Invalid use of Null",
        424 => "Object required",
        438 => "Object doesn't support this property or method",
        448 => "Named argument not found",
        449 => "Argument not optional",
        450 => "Wrong number of arguments or invalid property assignment",
        457 => "This key is already associated with an element of this collection",
        1004 => "Application-defined or object-defined error",
        _ => "Application-defined or object-defined error",
    };
    Fault(Box::new((n, t.into())))
}
pub fn fail<T>(n: i32) -> Res<T> {
    Result::Err(fault(n))
}
pub fn say<T>(n: i32, t: impl Into<String>) -> Res<T> {
    Result::Err(Fault(Box::new((n, t.into()))))
}

impl From<&str> for Val {
    fn from(s: &str) -> Val {
        Str(s.into())
    }
}
impl From<String> for Val {
    fn from(s: String) -> Val {
        Str(s.into())
    }
}
impl From<bool> for Val {
    fn from(b: bool) -> Val {
        Bool(b)
    }
}
impl From<f64> for Val {
    fn from(n: f64) -> Val {
        Double(n)
    }
}
impl From<usize> for Val {
    fn from(n: usize) -> Val {
        i32::try_from(n).map_or(Double(n as f64), Long)
    }
}
impl From<i32> for Val {
    fn from(n: i32) -> Val {
        Long(n)
    }
}

/// Halves go to the even neighbour.
pub fn round_even(n: f64) -> f64 {
    n.round_ties_even()
}

/// A number the way VBA writes it: up to 15 digits, E+15 beyond.
pub fn number(n: f64, digits: usize) -> String {
    if n == 0.0 {
        return "0".into();
    }
    if !n.is_finite() {
        return if n.is_nan() { "-nan(ind)".into() } else if n > 0.0 { "inf".into() } else { "-inf".into() };
    }
    let s = format!("{:.*e}", digits - 1, n);
    let (m, e) = s.split_once('e').unwrap();
    let e: i32 = e.parse().unwrap();
    let (sign, m) = m.strip_prefix('-').map_or(("", m), |m| ("-", m));
    let d: String = m.chars().filter(|c| *c != '.').collect();
    let d = d.trim_end_matches('0');
    if e >= digits as i32 || e < -4 && d.len() as i32 - e > digits as i32 {
        return format!("{sign}{}{}{}E{}{:02}", &d[..1], if d.len() > 1 { "." } else { "" }, &d[1..], if e < 0 { '-' } else { '+' }, e.abs());
    }
    if e < 0 {
        format!("{sign}0.{}{d}", "0".repeat((-e - 1) as usize))
    } else if d.len() as i32 <= e + 1 {
        format!("{sign}{d}{}", "0".repeat((e + 1) as usize - d.len()))
    } else {
        format!("{sign}{}.{}", &d[..e as usize + 1], &d[e as usize + 1..])
    }
}

/// Reads a number as VBA does from text: blanks around, a sign, thousands, a currency sign, &H and &O.
pub fn parse(s: &str) -> Option<f64> {
    let s = s.trim();
    if let Some(h) = s.strip_prefix("&H").or(s.strip_prefix("&h")) {
        let h = h.trim_end_matches('&');
        let n = i64::from_str_radix(h, 16).ok()?;
        return Some(if h.len() <= 4 { n as u16 as i16 as f64 } else { n as u32 as i32 as f64 });
    }
    if let Some(o) = s.strip_prefix("&O").or(s.strip_prefix("&o")) {
        return i64::from_str_radix(o.trim_end_matches('&'), 8).ok().map(|n| n as f64);
    }
    let (neg, s) = match s.strip_prefix('(').and_then(|s| s.strip_suffix(')')) {
        Some(s) => (true, s),
        None => (false, s),
    };
    let (neg, s) = s.strip_prefix('-').map_or((neg, s), |s| (true, s.trim_start()));
    let s = s.strip_prefix('+').unwrap_or(s);
    let s = s.strip_prefix(['$', '€', '£']).unwrap_or(s).trim_end();
    if !s.starts_with(|c: char| c.is_ascii_digit() || c == '.') || !s.bytes().all(|c| c.is_ascii_digit() || b".,eEdD+-".contains(&c)) {
        return None;
    }
    let point = s.find('.').unwrap_or(s.len());
    if s[point..].contains(',') {
        return None;
    }
    let n: f64 = s.replace(',', "").replace(['d', 'D'], "e").parse().ok()?;
    Some(if neg { -n } else { n })
}

impl Val {
    pub fn type_name(&self) -> String {
        match self {
            Empty => "Empty",
            Null => "Null",
            Missing | Err(_) => "Error",
            Bool(_) => "Boolean",
            Byte(_) => "Byte",
            Int(_) => "Integer",
            Long(_) => "Long",
            Big(_) => "LongLong",
            Single(_) => "Single",
            Double(_) => "Double",
            Money(_) => "Currency",
            Date(_) => "Date",
            Str(_) => "String",
            Arr(a) => return format!("{}()", a.ty.name()),
            Rec(_) => "Record",
            Obj(o) => return o.name(),
        }
        .into()
    }
    pub fn var_type(&self) -> i32 {
        match self {
            Empty => 0,
            Null => 1,
            Int(_) => 2,
            Long(_) => 3,
            Single(_) => 4,
            Double(_) => 5,
            Money(_) => 6,
            Date(_) => 7,
            Str(_) => 8,
            Obj(_) => 9,
            Missing | Err(_) => 10,
            Bool(_) => 11,
            Byte(_) => 17,
            Big(_) => 20,
            Rec(_) => 36,
            Arr(a) => 8192 + a.ty.zero(&[]).var_type_or(12, &a.ty),
        }
    }
    fn var_type_or(&self, variant: i32, t: &Type) -> i32 {
        if *t == Type::Variant { variant } else { self.var_type() }
    }
    /// Its number, if it is one or reads as one.
    pub fn num(&self) -> Res<f64> {
        Ok(match self {
            Double(n) | Date(n) => *n,
            Long(n) => *n as f64,
            Int(n) => *n as f64,
            Empty => 0.0,
            Bool(b) => -(*b as i32 as f64),
            Byte(n) => *n as f64,
            Big(n) => *n as f64,
            Single(n) => *n as f64,
            Money(n) => *n as f64 / 1e4,
            Str(s) => match parse(s) {
                Some(n) => n,
                None => return fail(13),
            },
            Null => return fail(94),
            Missing => return fail(449),
            _ => return fail(13),
        })
    }
    pub fn long(&self) -> Res<i32> {
        if let Long(n) = self {
            return Ok(*n);
        }
        let n = round_even(self.num()?);
        if (-2147483648.0..=2147483647.0).contains(&n) { Ok(n as i32) } else { fail(6) }
    }
    pub fn truth(&self) -> Res<bool> {
        match self {
            Bool(b) => Ok(*b),
            Null => fail(94),
            Str(s) if s.eq_ignore_ascii_case("true") => Ok(true),
            Str(s) if s.eq_ignore_ascii_case("false") => Ok(false),
            v => Ok(v.num()? != 0.0),
        }
    }
    pub fn text(&self) -> Res<Rc<str>> {
        Ok(match self {
            Str(s) => s.clone(),
            Empty => "".into(),
            Bool(b) => if *b { "True" } else { "False" }.into(),
            Byte(n) => n.to_string().into(),
            Int(n) => n.to_string().into(),
            Long(n) => n.to_string().into(),
            Big(n) => n.to_string().into(),
            Single(n) => number(*n as f64, 7).into(),
            Double(n) => number(*n, 15).into(),
            Money(n) => {
                let s = format!("{}{}.{:04}", if *n < 0 { "-" } else { "" }, (n / 10000).abs(), (n % 10000).abs());
                s.trim_end_matches('0').trim_end_matches('.').into()
            }
            Date(n) => crate::format::date_text(*n).into(),
            Err(n) => format!("Error {n}").into(),
            Null => return fail(94),
            Missing => return fail(449),
            _ => return fail(13),
        })
    }
    pub fn is_num(&self) -> bool {
        matches!(self, Bool(_) | Byte(_) | Int(_) | Long(_) | Big(_) | Single(_) | Double(_) | Money(_))
    }
    /// Turns into the type of a variable.
    pub fn to(self, t: &Type) -> Res<Val> {
        let whole = |v: &Val, lo: f64, hi: f64| -> Res<f64> {
            let n = round_even(match v { Str(s) if s.eq_ignore_ascii_case("true") => -1.0, Str(s) if s.eq_ignore_ascii_case("false") => 0.0, v => v.num()? });
            if (lo..=hi).contains(&n) { Ok(n) } else { fail(6) }
        };
        Ok(match (t, self) {
            (Type::Variant, v) => v,
            (Type::Long, v @ Long(_)) | (Type::Double, v @ Double(_)) | (Type::Str, v @ Str(_)) | (Type::Bool, v @ Bool(_)) | (Type::Int, v @ Int(_)) | (Type::Date, v @ Date(_)) => v,
            (Type::Bool, v) => Bool(v.truth()?),
            (Type::Byte, v) => Byte(whole(&v, 0.0, 255.0)? as u8),
            (Type::Int, v) => Int(whole(&v, -32768.0, 32767.0)? as i16),
            (Type::Long, v) => Long(whole(&v, -2147483648.0, 2147483647.0)? as i32),
            (Type::Big, Big(n)) => Big(n),
            (Type::Big, v) => Big(whole(&v, -9.3e18, 9.2e18)? as i64),
            (Type::Single, v) => {
                let n = v.num()?;
                if n.is_finite() && n.abs() > f32::MAX as f64 {
                    return fail(6);
                }
                Single(n as f32)
            }
            (Type::Double, v) => Double(v.num()?),
            (Type::Money, v @ Money(_)) => v,
            (Type::Money, v) => {
                let n = round_even(v.num()? * 1e4);
                if n.abs() > 9.2e18 {
                    return fail(6);
                }
                Money(n as i64)
            }
            (Type::Date, Str(s)) => Date(crate::format::read_date(&s).or(parse(&s)).ok_or(fault(13))?),
            (Type::Date, v) => Date(v.num()?),
            (Type::Str, v) => Str(v.text()?),
            (Type::Fixed(n), v) => Str(format!("{:n$.n$}", v.text()?, n = *n).into()),
            (Type::Obj, v @ Obj(_)) => v,
            (Type::Obj, Empty) => Obj(crate::run::Obj::Nothing),
            (Type::Obj, _) => return fail(91),
            (Type::Rec(i), Rec(r)) if r.ty == *i => Rec(r),
            (Type::Rec(_), _) => return fail(13),
            (Type::Arr(_), v @ Arr(_)) => v,
            (Type::Arr(_), _) => return fail(13),
        })
    }
    pub fn array(items: Vec<Val>, first: i32) -> Val {
        Arr(Rc::new(Array { dims: vec![(first, first + items.len() as i32 - 1)], items, ty: Type::Variant, fixed: false }))
    }
    /// A block of rows and columns, both from 1. `items` go down the first column first.
    pub fn grid(rows: usize, cols: usize, items: Vec<Val>) -> Val {
        Arr(Rc::new(Array { dims: vec![(1, rows as i32), (1, cols as i32)], items, ty: Type::Variant, fixed: false }))
    }
}

impl Type {
    pub fn name(&self) -> &'static str {
        match self {
            Type::Variant => "Variant",
            Type::Bool => "Boolean",
            Type::Byte => "Byte",
            Type::Int => "Integer",
            Type::Long => "Long",
            Type::Big => "LongLong",
            Type::Single => "Single",
            Type::Double => "Double",
            Type::Money => "Currency",
            Type::Date => "Date",
            Type::Str | Type::Fixed(_) => "String",
            Type::Obj => "Object",
            Type::Rec(_) => "Record",
            Type::Arr(t) => t.name(),
        }
    }
    /// What a new variable holds. `recs` are the Type blocks.
    pub fn zero(&self, recs: &[Rc<RecType>]) -> Val {
        match self {
            Type::Variant => Empty,
            Type::Bool => Bool(false),
            Type::Byte => Byte(0),
            Type::Int => Int(0),
            Type::Long => Long(0),
            Type::Big => Big(0),
            Type::Single => Single(0.0),
            Type::Double => Double(0.0),
            Type::Money => Money(0),
            Type::Date => Date(0.0),
            Type::Str => Str("".into()),
            Type::Fixed(n) => Str("\0".repeat(*n).into()),
            Type::Obj => Obj(crate::run::Obj::Nothing),
            Type::Rec(i) => match recs.get(*i) {
                Some(r) => Rec(Rc::new(Record { ty: *i, names: r.names.clone(), vals: r.fields.iter().map(|(t, d)| if d.is_empty() { t.zero(recs) } else { array(d, t, recs, true) }).collect() })),
                None => Empty,
            },
            Type::Arr(t) => Arr(Rc::new(Array { dims: vec![], items: vec![], ty: (**t).clone(), fixed: false })),
        }
    }
}
#[derive(Debug, Default)]
pub struct RecType {
    pub names: Rc<Vec<Rc<str>>>,
    pub fields: Vec<(Type, Vec<(i32, i32)>)>,
}

/// A new array with these bounds; the caller has checked them.
pub fn array(dims: &[(i32, i32)], ty: &Type, recs: &[Rc<RecType>], fixed: bool) -> Val {
    let n = dims.iter().map(|d| (d.1 - d.0 + 1).max(0) as usize).product();
    Arr(Rc::new(Array { dims: dims.into(), items: vec![ty.zero(recs); n], ty: ty.clone(), fixed }))
}
impl Array {
    #[inline]
    pub fn at(&self, ix: &[Val]) -> Res<usize> {
        if ix.len() != self.dims.len() {
            return fail(9);
        }
        let (mut at, mut step) = (0usize, 1usize);
        for (v, (lo, hi)) in ix.iter().zip(&self.dims) {
            let i = v.long()?;
            if i < *lo || i > *hi {
                return fail(9);
            }
            at += (i - lo) as usize * step;
            step *= (hi - lo + 1) as usize;
        }
        Ok(at)
    }
}

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Op {
    Add, Sub, Mul, Div, IntDiv, Mod, Pow, Join, Eq, Ne, Lt, Le, Gt, Ge, And, Or, Xor, Eqv, Imp, Like, Is,
}

/// How far a number type goes: the result of two is the wider one.
fn rank(v: &Val) -> u8 {
    match v {
        Byte(_) => 1,
        Bool(_) | Int(_) | Empty => 2,
        Long(_) => 3,
        Big(_) => 4,
        Single(_) => 5,
        Money(_) => 7,
        Date(_) => 8,
        _ => 6,
    }
}
fn fit(n: f64, r: u8) -> Res<Val> {
    Ok(match r {
        1 if (0.0..=255.0).contains(&n) => Byte(n as u8),
        2 if n.abs() <= 32767.0 || n == -32768.0 => Int(n as i16),
        3 if (-2147483648.0..=2147483647.0).contains(&n) => Long(n as i32),
        1..=3 => return fail(6),
        4 => if n.abs() < 9.2e18 { Big(n as i64) } else { return fail(6) },
        5 => Single(n as f32),
        8 => Date(n),
        _ if n.is_finite() => Double(n),
        _ => return fail(6),
    })
}

/// Text or number: how two values compare.
pub fn order(a: &Val, b: &Val, fold: bool) -> Res<Ordering> {
    Ok(match (a, b) {
        (Long(a), Long(b)) => a.cmp(b),
        (Double(a), Double(b)) => a.partial_cmp(b).unwrap_or(Ordering::Equal),
        (Str(a), Str(b)) => if fold { a.to_lowercase().cmp(&b.to_lowercase()) } else { a.chars().cmp(b.chars()) },
        (Empty, Str(b)) => "".cmp(b),
        (Str(a), Empty) => (**a).cmp(""),
        (Err(a), Err(b)) => a.cmp(b),
        // A number that stands against text: as numbers where the text reads as one, else a number is less.
        (Str(s), n) if n.is_num() || matches!(n, Date(_)) => match parse(s) {
            Some(v) => v.partial_cmp(&n.num()?).unwrap_or(Ordering::Equal),
            None => return fail(13),
        },
        (n, Str(_)) if n.is_num() || matches!(n, Date(_)) => order(b, a, fold)?.reverse(),
        _ => a.num()?.partial_cmp(&b.num()?).unwrap_or(Ordering::Equal),
    })
}

pub fn binary(op: Op, a: &Val, b: &Val, fold: bool) -> Res<Val> {
    use Op::*;
    // The common cases first.
    match (op, a, b) {
        (Add, Long(x), Long(y)) => return x.checked_add(*y).map(Long).ok_or(fault(6)),
        (Sub, Long(x), Long(y)) => return x.checked_sub(*y).map(Long).ok_or(fault(6)),
        (Mul, Long(x), Long(y)) => return x.checked_mul(*y).map(Long).ok_or(fault(6)),
        (Add, Double(x), Double(y)) if (x + y).is_finite() => return Ok(Double(x + y)),
        (Mul, Double(x), Double(y)) if (x * y).is_finite() => return Ok(Double(x * y)),
        _ => {}
    }
    if (matches!(a, Err(_)) || matches!(b, Err(_)))
        && !(matches!((a, b), (Err(_), Err(_))) && matches!(op, Eq | Ne))
    {
        return fail(13);
    }
    match op {
        Join => {
            if matches!((a, b), (Null, Null)) {
                return Ok(Null);
            }
            let (x, y) = (if matches!(a, Null) { "".into() } else { a.text()? }, if matches!(b, Null) { "".into() } else { b.text()? });
            return Ok(Str(if x.is_empty() { y } else if y.is_empty() { x } else { [&*x, &*y].concat().into() }));
        }
        And if matches!((a, b), (Null, _) | (_, Null)) => {
            let other = if matches!(a, Null) { b } else { a };
            return Ok(if !matches!(other, Null) && !other.truth()? { Bool(false) } else { Null });
        }
        Or if matches!((a, b), (Null, _) | (_, Null)) => {
            let other = if matches!(a, Null) { b } else { a };
            return Ok(if !matches!(other, Null) && other.truth()? { Bool(true) } else { Null });
        }
        _ if matches!(a, Null) || matches!(b, Null) => return Ok(Null),
        Eq | Ne | Lt | Le | Gt | Ge => {
            // In a Variant a number and a text that is none are never equal.
            let o = match (a, b) {
                (Str(s), n) if n.is_num() && parse(s).is_none() => Ordering::Greater,
                (n, Str(s)) if n.is_num() && parse(s).is_none() => Ordering::Less,
                _ => order(a, b, fold)?,
            };
            return Ok(Bool(match op {
                Eq => o.is_eq(),
                Ne => o.is_ne(),
                Lt => o.is_lt(),
                Le => o.is_le(),
                Gt => o.is_gt(),
                _ => o.is_ge(),
            }));
        }
        Like => return Ok(Bool(like(&a.text()?, &b.text()?, fold))),
        And | Or | Xor | Eqv | Imp => {
            let f = |x: i64, y: i64| match op {
                And => x & y,
                Or => x | y,
                Xor => x ^ y,
                Eqv => !(x ^ y),
                _ => !x | y,
            };
            if let (Bool(x), Bool(y)) = (a, b) {
                return Ok(Bool(f(-(*x as i64), -(*y as i64)) != 0));
            }
            let t = |v: &Val| match v { Str(_) if parse(&v.text()?).is_none() => Ok(-(v.truth()? as i64)), v => Ok(round_even(v.num()?) as i64) };
            let n = f(t(a)?, t(b)?);
            return Ok(if rank(a) <= 2 && rank(b) <= 2 { Int(n as i16) } else if matches!((a, b), (Big(_), _) | (_, Big(_))) { Big(n) } else { Long(i32::try_from(n).or(fail(6))?) });
        }
        Add if matches!((a, b), (Str(_), Str(_))) => return binary(Join, a, b, fold),
        Add if matches!((a, b), (Str(_), Empty) | (Empty, Str(_))) => return binary(Join, a, b, fold),
        _ => {}
    }
    let (x, y, r) = (a.num()?, b.num()?, rank(a).max(rank(b)));
    match op {
        Add | Sub | Mul if r == 7 && op != Mul => {
            let m = |v: &Val| match v { Money(n) => *n, v => (v.num().unwrap_or(0.0) * 1e4).round() as i64 };
            let (p, q) = (m(a), m(b));
            if op == Add { p.checked_add(q) } else { p.checked_sub(q) }.map(Money).ok_or(fault(6))
        }
        Mul if r == 7 => Double(x * y).to(&Type::Money),
        Add => fit(x + y, r),
        // The days between two dates are a number.
        Sub => fit(x - y, if matches!((a, b), (Date(_), Date(_))) { 6 } else { r }),
        Mul => fit(x * y, if r == 8 { 6 } else { r }),
        Div => {
            if y == 0.0 {
                return fail(if x == 0.0 { 6 } else { 11 });
            }
            if r == 5 && !matches!(a, Long(_)) && !matches!(b, Long(_)) { fit(x / y, 5) } else { fit(x / y, 6) }
        }
        IntDiv | Mod => {
            let whole = |n: f64| -> Res<i64> { if n.abs() < 9.2e18 { Ok(round_even(n) as i64) } else { fail(6) } };
            let (p, q) = (whole(x)?, whole(y)?);
            if q == 0 {
                return fail(11);
            }
            let n = if op == Mod { p.wrapping_rem(q) } else { p.wrapping_div(q) };
            if r <= 2 { fit(n as f64, r) } else if r == 4 { Ok(Big(n)) } else { i32::try_from(n).map(Long).or(fail(6)) }
        }
        Pow => {
            if x == 0.0 && y < 0.0 || x < 0.0 && y.fract() != 0.0 {
                return fail(5);
            }
            fit(x.powf(y), 6)
        }
        _ => fail(13),
    }
}

pub fn negate(v: &Val) -> Res<Val> {
    Ok(match v {
        Null => Null,
        Int(n) => n.checked_neg().map(Int).ok_or(fault(6))?,
        Long(n) => n.checked_neg().map(Long).ok_or(fault(6))?,
        Big(n) => Big(-n),
        Empty => Int(0),
        Bool(b) => Int(*b as i16),
        Byte(n) => Int(-(*n as i16)),
        Money(n) => Money(-n),
        Single(n) => Single(-n),
        Date(n) => Date(-n),
        v => Double(-v.num()?),
    })
}
pub fn not(v: &Val) -> Res<Val> {
    Ok(match v {
        Null => Null,
        Bool(b) => Bool(!b),
        Byte(n) => Byte(!n),
        Int(n) => Int(!n),
        Empty => Int(-1),
        Big(n) => Big(!n),
        Str(s) if parse(s).is_none() => Bool(!v.truth()?),
        v => Long(!v.long()?),
    })
}

/// The Like operator: ? * # [a-z] [!a-z]
pub fn like(s: &str, p: &str, fold: bool) -> bool {
    let low = |s: &str| if fold { s.to_lowercase() } else { s.into() }.chars().collect::<Vec<char>>();
    fn go(s: &[char], p: &[char]) -> bool {
        // Going back only to the last star keeps this quick.
        let (mut i, mut j, mut back) = (0, 0, None);
        loop {
            if j == p.len() && i == s.len() {
                return true;
            }
            let step = if j == p.len() {
                None
            } else {
                match p[j] {
                    '*' => {
                        back = Some((i, j));
                        j += 1;
                        continue;
                    }
                    '?' => (i < s.len()).then_some(1),
                    '#' => s.get(i).filter(|c| c.is_ascii_digit()).map(|_| 1),
                    '[' if p[j + 1..].contains(&']') => {
                        let end = j + 1 + p[j + 1..].iter().position(|c| *c == ']').unwrap();
                        let (no, set) = if p[j + 1] == '!' { (true, &p[j + 2..end]) } else { (false, &p[j + 1..end]) };
                        let hit = |c: char| {
                            let mut k = 0;
                            while k < set.len() {
                                if k + 2 < set.len() && set[k + 1] == '-' {
                                    if (set[k]..=set[k + 2]).contains(&c) {
                                        return true;
                                    }
                                    k += 3;
                                } else {
                                    if set[k] == c {
                                        return true;
                                    }
                                    k += 1;
                                }
                            }
                            false
                        };
                        if end == j + 1 {
                            j = end + 1;
                            continue;
                        }
                        s.get(i).filter(|c| hit(**c) != no).map(|_| end - j + 1)
                    }
                    c => s.get(i).filter(|x| **x == c).map(|_| 1),
                }
            };
            match (step, back) {
                (Some(n), _) => {
                    i += 1;
                    j += n;
                }
                (None, Some((bi, bj))) if bi < s.len() => {
                    back = Some((bi + 1, bj));
                    (i, j) = (bi + 1, bj + 1);
                }
                _ => return false,
            }
        }
    }
    go(&low(s), &low(p))
}
