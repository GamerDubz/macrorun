//! The functions that come with VBA, text files, and the helpers macros create with CreateObject.

use crate::calc;
use crate::format::{DAYS, MONTHS, hms, read_date, serial, show, weekday, ymd};
pub use crate::names::G as Func;
use crate::names::N;
use crate::parse::Name;
use crate::run::{Args, Coll, Obj, OpenFile, Vm};
use crate::value::{Res, Type, Val, binary, fail, fault, like, number, order, parse, round_even, say};
use std::cell::RefCell;
use std::path::PathBuf;
use std::rc::Rc;

pub fn func(name: &str) -> Option<Func> {
    match Func::lookup_name(&name.replace(' ', "_")) { Func::other => None, f => Some(f) }
}
const HIGH: &str = "€\u{81}‚ƒ„…†‡ˆ‰Š‹Œ\u{8D}Ž\u{8F}\u{90}‘’“”•–—˜™š›œ\u{9D}žŸ";
/// A character of Windows-1252.
pub fn ansi(b: u8) -> char {
    if (128..160).contains(&b) { HIGH.chars().nth(b as usize - 128).unwrap() } else { b as char }
}
pub fn to_ansi(c: char) -> u8 {
    match c as u32 { n @ (0..=127 | 160..=255) => n as u8, _ => HIGH.chars().position(|h| h == c).map_or(b'?', |i| i as u8 + 128) }
}
pub fn bytes(s: &str) -> Vec<u8> {
    s.chars().map(to_ansi).collect()
}
/// Chr and the like in constants.
pub fn constant(name: &str, a: &[Val]) -> Option<Val> {
    let n = |i: usize| a.get(i)?.long().ok();
    Some(match name {
        "chr" => ansi(u8::try_from(n(0)?).ok()?).to_string().into(),
        "chrw" => char::from_u32(n(0)? as u32 & 0xFFFF)?.to_string().into(),
        "rgb" => Val::Long(n(0)?.clamp(0, 255) | n(1)?.clamp(0, 255) << 8 | n(2)?.clamp(0, 255) << 16),
        "cdate" => a.first()?.clone().to(&Type::Date).ok()?,
        "dateserial" => Val::Date(date_serial(n(0)?, n(1)?, n(2)?)?),
        _ => return None,
    })
}
fn date_serial(y: i32, m: i32, d: i32) -> Option<f64> {
    let y = match y { 0..=29 => y + 2000, 30..=99 => y + 1900, y => y };
    (y.abs() < 11000 && m.abs() < 200_000 && d.abs() < 5_000_000).then(|| serial(y, m, d)).filter(|n| (-657434.0..2958466.0).contains(n))
}

/// Puts named arguments in their places.
pub fn by_name(f: &str, l: Vec<(Option<Rc<str>>, Val)>) -> Res<Vec<Val>> {
    let names = match f {
        "msgbox" => "prompt buttons title helpfile context",
        "inputbox" => "prompt title default xpos ypos helpfile context",
        "split" => "expression delimiter limit compare",
        "join" => "sourcearray delimiter",
        "replace" => "expression find replace start count compare",
        "instr" => "start string1 string2 compare",
        "instrrev" => "stringcheck stringmatch start compare",
        "strcomp" => "string1 string2 compare",
        "strconv" => "string conversion localeid",
        "format" => "expression format firstdayofweek firstweekofyear",
        "dateadd" => "interval number date",
        "datediff" => "interval date1 date2 firstdayofweek firstweekofyear",
        "datepart" => "interval date firstdayofweek firstweekofyear",
        "dateserial" => "year month day",
        "timeserial" => "hour minute second",
        "weekday" => "date firstdayofweek",
        "weekdayname" => "weekday abbreviate firstdayofweek",
        "monthname" => "month abbreviate",
        "round" => "number numdigitsafterdecimal",
        "left" | "right" => "string length",
        "mid" => "string start length",
        "string" => "number character",
        "filter" => "sourcearray match include compare",
        "formatnumber" | "formatcurrency" | "formatpercent" => "expression numdigitsafterdecimal includeleadingdigit useparensfornegativenumbers groupdigits",
        "rgb" => "red green blue",
        "iif" => "expression truepart falsepart",
        "createobject" => "class servername",
        "dir" => "pathname attributes",
        _ => return fail(448),
    };
    let mut o = vec![];
    for (n, v) in l {
        let i = match n { None => o.len(), Some(n) => names.split(' ').position(|x| *x == *n).ok_or_else(|| fault(448))? };
        while o.len() <= i {
            o.push(Val::Missing);
        }
        o[i] = v;
    }
    Ok(o)
}

/// The place of `b` in `a`, from character `from`.
fn seek(a: &str, b: &str, from: usize, fold: bool) -> Option<usize> {
    let low = |s: &str| if fold { s.to_lowercase() } else { s.into() };
    if a.is_ascii() && b.is_ascii() {
        return a.get(from..).and_then(|x| low(x).find(&low(b))).map(|i| i + from);
    }
    let one = |s: &str| s.chars().map(|c| if fold { c.to_lowercase().next().unwrap_or(c) } else { c }).collect::<Vec<_>>();
    let (x, y) = (one(a), one(b));
    (from..=x.len()).find(|i| x[*i..].starts_with(&y))
}
fn week(n: f64, first: i32, kind: i32) -> f64 {
    let first = if first == 0 { 1 } else { first };
    let start = |y: i32| {
        let jan = serial(y, 1, 1);
        let off = (weekday(jan) - first).rem_euclid(7);
        match kind { 2 => jan - off as f64 + if off > 3 { 7.0 } else { 0.0 }, 3 => jan - off as f64 + if off > 0 { 7.0 } else { 0.0 }, _ => jan - off as f64 }
    };
    let y = ymd(n).0;
    let d = n.floor();
    let from = if kind != 1 && kind != 0 && d >= start(y + 1) { start(y + 1) } else if d < start(y) { start(y - 1) } else { start(y) };
    ((d - from) / 7.0).floor() + 1.0
}

pub fn call(vm: &mut Vm, f: Func, name: &str, a: Vec<Val>) -> Res<Val> {
    // Most functions take the value of an object, a few look at the object itself.
    let mut a = a;
    if !matches!(f, Func::isobject | Func::typename | Func::isarray | Func::array | Func::iif | Func::choose | Func::switch | Func::vartype | Func::callbyname | Func::isempty | Func::iserror | Func::ismissing) {
        for v in &mut a {
            if matches!(v, Val::Obj(_)) {
                *v = vm.plain(std::mem::replace(v, Val::Empty))?;
            }
        }
    }
    let has = |i: usize| a.get(i).is_some_and(|v| !matches!(v, Val::Missing));
    let arg = |i: usize| a.get(i).filter(|v| !matches!(v, Val::Missing)).ok_or_else(|| fault(449));
    let n = |i: usize| arg(i)?.num();
    let long = |i: usize| arg(i)?.long();
    let or = |i: usize, d: i32| if has(i) { a[i].long() } else { Ok(d) };
    let t = |i: usize| arg(i)?.text();
    let date = |i: usize| -> Res<f64> { match arg(i)?.clone().to(&Type::Date)? { Val::Date(n) => Ok(n), _ => fail(13) } };
    // Text functions give Null for Null.
    if matches!(f, Func::left | Func::right | Func::mid | Func::lcase | Func::ucase | Func::trim | Func::ltrim | Func::rtrim | Func::len | Func::instr | Func::abs | Func::int | Func::fix | Func::round | Func::sgn | Func::year | Func::month | Func::day | Func::hour | Func::minute | Func::second | Func::weekday | Func::strcomp | Func::hex | Func::oct | Func::asc) && a.iter().any(|v| matches!(v, Val::Null)) {
        return if matches!(f, Func::asc) { fail(94) } else { Ok(Val::Null) };
    }
    let cut = |s: &str, from: usize, n: usize| -> String { if s.is_ascii() { let from = from.min(s.len()); s[from..from.saturating_add(n).min(s.len())].into() } else { s.chars().skip(from).take(n).collect() } };
    let count = |s: &str| if s.is_ascii() { s.len() } else { s.encode_utf16().count() };
    let same = |d: f64| -> Val {
        // Int and Fix keep the type.
        match &a[0] {
            Val::Int(_) | Val::Long(_) | Val::Big(_) | Val::Byte(_) => a[0].clone(),
            Val::Single(_) => Val::Single(d as f32),
            Val::Money(_) => Val::Money((d * 1e4) as i64),
            Val::Date(_) => Val::Date(d),
            Val::Bool(_) | Val::Empty => Val::Int(d as i16),
            _ => Val::Double(d),
        }
    };
    let conv = |ty: Type| arg(0)?.clone().to(&ty);
    Ok(match f {
        Func::len => match arg(0)? { v @ (Val::Int(_) | Val::Long(_) | Val::Double(_) | Val::Single(_) | Val::Bool(_) | Val::Byte(_)) if false => v.clone(), _ => count(&t(0)?).into() },
        Func::lenb => (count(&t(0)?) * 2).into(),
        Func::left | Func::right => {
            let (s, k) = (t(0)?, long(1)?);
            if k < 0 {
                return fail(5);
            }
            let len = s.chars().count();
            let k = (k as usize).min(len);
            if f == Func::left { cut(&s, 0, k) } else { cut(&s, len - k, k) }.into()
        }
        Func::mid => {
            let (s, from, k) = (t(0)?, long(1)?, or(2, i32::MAX)?);
            if from < 1 || k < 0 {
                return fail(5);
            }
            cut(&s, from as usize - 1, k as usize).into()
        }
        Func::lcase => t(0)?.to_lowercase().into(),
        Func::ucase => t(0)?.to_uppercase().into(),
        Func::trim => t(0)?.trim_matches(' ').into(),
        Func::ltrim => t(0)?.trim_start_matches(' ').into(),
        Func::rtrim => t(0)?.trim_end_matches(' ').into(),
        Func::instr => {
            // InStr([start,] text, what [, compare])
            let first = a.len() > 2 && !(matches!(a[0], Val::Str(_)) && parse(&a[0].text()?).is_none());
            let (from, i) = if first { (or(0, 1)?, 1) } else { (1, 0) };
            let (x, y, k) = (t(i)?, t(i + 1)?, or(i + 2, 0)?);
            if from < 1 {
                return fail(5);
            }
            let from = from as usize - 1;
            Val::Long(if x.is_empty() || from >= x.chars().count() && !(y.is_empty() && from == 0) { 0 } else if y.is_empty() { from as i32 + 1 } else { seek(&x, &y, from, k == 1).map_or(0, |i| i as i32 + 1) })
        }
        Func::instrrev => {
            let (x, y, from, k) = (t(0)?, t(1)?, or(2, -1)?, or(3, 0)?);
            let len = x.chars().count();
            let end = if from == -1 { len } else if from < 1 { return fail(5) } else { from as usize };
            if end > len || x.is_empty() {
                return Ok(Val::Long(0));
            }
            let x = cut(&x, 0, end);
            let (mut at, mut hit) = (0, 0);
            if y.is_empty() {
                return Ok(Val::Long(end as i32));
            }
            while let Some(i) = seek(&x, &y, at, k == 1) {
                hit = i + 1;
                at = i + 1;
            }
            hit.into()
        }
        Func::replace => {
            let (s, x, y, from, k, fold) = (t(0)?, t(1)?, t(2)?, or(3, 1)?, or(4, -1)?, or(5, 0)? == 1);
            if from < 1 || k < -1 {
                return fail(5);
            }
            let s = cut(&s, from as usize - 1, usize::MAX);
            if x.is_empty() {
                return Ok(s.into());
            }
            if !fold && k == -1 {
                return Ok(s.replace(&*x, &y).into());
            }
            let c: Vec<char> = s.chars().collect();
            let (mut o, mut at, mut left, w) = (String::new(), 0, k, x.chars().count());
            while left != 0 && let Some(i) = seek(&s, &x, at, fold) {
                o.extend(&c[at..i]);
                o += &y;
                at = i + w;
                left -= 1;
            }
            o.extend(&c[at..]);
            o.into()
        }
        Func::split => {
            let (s, sep, k, fold) = (t(0)?, if has(1) { t(1)? } else { " ".into() }, or(2, -1)?, or(3, 0)? == 1);
            if s.is_empty() {
                return Ok(string_array(vec![]));
            }
            if sep.is_empty() {
                return Ok(string_array(vec![Val::Str(s)]));
            }
            if fold {
                let c: Vec<char> = s.chars().collect();
                let (mut o, mut at) = (vec![], 0);
                while let Some(i) = seek(&s, &sep, at, true).filter(|_| k < 0 || (o.len() as i32) < k - 1) {
                    o.push(c[at..i].iter().collect::<String>().into());
                    at = i + sep.chars().count();
                }
                o.push(c[at..].iter().collect::<String>().into());
                return Ok(string_array(o));
            }
            string_array(if k > 0 { s.splitn(k as usize, &*sep).map(Val::from).collect() } else { s.split(&*sep).map(Val::from).collect() })
        }
        Func::join => {
            let Val::Arr(x) = arg(0)? else { return fail(13) };
            if x.dims.len() > 1 {
                return fail(5);
            }
            let sep = if has(1) { t(1)? } else { " ".into() };
            x.items.iter().map(|v| v.text().map(|t| t.to_string())).collect::<Res<Vec<_>>>()?.join(&sep).into()
        }
        Func::filter => {
            let Val::Arr(x) = arg(0)? else { return fail(13) };
            let (y, keep, fold) = (t(1)?, !has(2) || a[2].truth()?, or(3, 0)? == 1);
            let mut o = vec![];
            for v in &x.items {
                if seek(&v.text()?, &y, 0, fold).is_some() == keep {
                    o.push(Val::Str(v.text()?));
                }
            }
            string_array(o)
        }
        Func::space | Func::string => {
            let k = long(0)?;
            if !(0..=100_000_000).contains(&k) {
                return fail(5);
            }
            let c = if f == Func::space { ' ' } else { match arg(1)? { Val::Str(s) => s.chars().next().ok_or_else(|| fault(5))?, v => ansi(v.long()? as u8) } };
            std::iter::repeat_n(c, k as usize).collect::<String>().into()
        }
        Func::strreverse => t(0)?.chars().rev().collect::<String>().into(),
        Func::strcomp => {
            let (x, y) = (Val::Str(t(0)?), Val::Str(t(1)?));
            Val::Int(order(&x, &y, or(2, 0)? == 1)? as i16)
        }
        Func::strconv => {
            let s = t(0)?;
            match long(1)? {
                1 => s.to_uppercase().into(),
                2 => s.to_lowercase().into(),
                3 => calc::proper(&s, |c| !c.is_whitespace()).into(),
                128 => Val::Arr(Rc::new(crate::value::Array { dims: vec![(0, s.chars().count() as i32 - 1)], items: bytes(&s).into_iter().map(Val::Byte).collect(), ty: Type::Byte, fixed: false })),
                64 => Val::Str(s),
                _ => return fail(5),
            }
        }
        Func::asc => Val::Int(to_ansi(t(0)?.chars().next().ok_or_else(|| fault(5))?) as i16),
        Func::ascw => Val::Int(t(0)?.encode_utf16().next().ok_or_else(|| fault(5))? as i16),
        Func::chr => ansi(u8::try_from(long(0)?).or(fail(5))?).to_string().into(),
        Func::chrw => char::from_u32(long(0)? as u32 & 0xFFFF).ok_or_else(|| fault(5))?.to_string().into(),
        Func::format => {
            let v = arg(0)?;
            let code = if has(1) { t(1)? } else { "".into() };
            if code.is_empty() {
                return Ok(match v { Val::Null => "".into(), v => Val::Str(v.text()?) });
            }
            show(v, &code, true).into()
        }
        Func::formatnumber | Func::formatcurrency | Func::formatpercent => {
            let v = n(0)? * if f == Func::formatpercent { 100.0 } else { 1.0 };
            let d = or(1, 2)?;
            let d = if d < 0 { 2 } else { d as usize };
            let zeros = if d > 0 { format!(".{}", "0".repeat(d)) } else { String::new() };
            let first = if or(2, -2)? == 0 { "#" } else { "0" };
            let body = if or(4, -2)? == 0 { format!("{first}{zeros}") } else { format!("#,##{first}{zeros}") };
            let s = show(&Val::Double(v.abs()), &body, false);
            let s = match f { Func::formatcurrency => format!("${s}"), Func::formatpercent => format!("{s}%"), _ => s };
            let zero = !s.contains(|c: char| ('1'..='9').contains(&c));
            let brackets = match or(3, -2)? { -2 => f == Func::formatcurrency, x => x != 0 };
            if v >= 0.0 || zero { s } else if brackets { format!("({s})") } else { format!("-{s}") }.into()
        }
        Func::formatdatetime => {
            let d = Val::Date(date(0)?);
            match or(1, 0)? { 1 => show(&d, "Long Date", true), 2 => show(&d, "Short Date", true), 3 => show(&d, "Long Time", true), 4 => show(&d, "Short Time", true), _ => d.text()?.to_string() }.into()
        }
        Func::val => {
            let s: String = t(0)?.chars().filter(|c| !matches!(c, ' ' | '\t' | '\n')).collect();
            if s.starts_with(['&']) {
                let k = 2 + s[2.min(s.len())..].chars().take_while(|c| c.is_ascii_hexdigit()).count();
                return Ok(Val::Double(parse(s.get(..k).unwrap_or("")).unwrap_or(0.0)));
            }
            let mut best = 0.0;
            let b = s.as_bytes();
            let mut k = matches!(b.first(), Some(b'-' | b'+')) as usize;
            k += b[k..].iter().take_while(|c| c.is_ascii_digit()).count();
            if b.get(k) == Some(&b'.') {
                k += 1 + b[k + 1..].iter().take_while(|c| c.is_ascii_digit()).count();
            }
            if let Ok(v) = s[..k].parse() {
                best = v;
                if matches!(b.get(k), Some(b'e' | b'E' | b'd' | b'D')) {
                    let sign = matches!(b.get(k + 1), Some(b'-' | b'+')) as usize;
                    let d = b[(k + 1 + sign).min(b.len())..].iter().take_while(|c| c.is_ascii_digit()).count();
                    if d > 0 {
                        best = s[..k + 1 + sign + d].replace(['d', 'D'], "e").parse().unwrap_or(best);
                    }
                }
            }
            best.into()
        }
        Func::str => { let s = arg(0)?.clone().to(&Type::Double).and(t(0))?; if s.starts_with('-') { Val::Str(s) } else { format!(" {s}").into() } }
        Func::hex | Func::oct => {
            let v = round_even(n(0)?);
            if v.abs() > 9e18 {
                return fail(6);
            }
            let v = v as i64;
            let v = if v < 0 { if matches!(a[0], Val::Int(_)) { v as u16 as u64 } else if v >= i32::MIN as i64 { v as u32 as u64 } else { v as u64 } } else { v as u64 };
            if f == Func::hex { format!("{v:X}") } else { format!("{v:o}") }.into()
        }

        Func::cint => conv(Type::Int)?,
        Func::clng => conv(Type::Long)?,
        Func::clnglng | Func::clngptr => conv(Type::Big)?,
        Func::cdbl | Func::cdec => conv(Type::Double)?,
        Func::csng => conv(Type::Single)?,
        Func::cbool => conv(Type::Bool)?,
        Func::cbyte => conv(Type::Byte)?,
        Func::ccur => conv(Type::Money)?,
        Func::cdate | Func::cvdate => conv(Type::Date)?,
        Func::cstr => conv(Type::Str)?,
        Func::cvar => arg(0)?.clone(),
        Func::cverr => Val::Err(long(0)?),
        Func::error => Val::Str(fault(or(0, vm.err.0)?).0.1.as_str().into()),

        Func::abs => match arg(0)? { Val::Int(x) => Val::Int(x.checked_abs().ok_or_else(|| fault(6))?), Val::Long(x) => Val::Long(x.checked_abs().ok_or_else(|| fault(6))?), Val::Money(x) => Val::Money(x.abs()), Val::Single(x) => Val::Single(x.abs()), Val::Byte(x) => Val::Byte(*x), v => v.num()?.abs().into() },
        Func::sgn => { let x = n(0)?; Val::Int(if x == 0.0 { 0 } else { x.signum() as i16 }) }
        Func::sqr => if n(0)? < 0.0 { return fail(5) } else { n(0)?.sqrt().into() },
        Func::sin => n(0)?.sin().into(),
        Func::cos => n(0)?.cos().into(),
        Func::tan => n(0)?.tan().into(),
        Func::atn => n(0)?.atan().into(),
        Func::exp => { let x = n(0)?.exp(); if x.is_finite() { x.into() } else { return fail(6) } }
        Func::log => if n(0)? <= 0.0 { return fail(5) } else { n(0)?.ln().into() },
        Func::int => same(n(0)?.floor()),
        Func::fix => same(n(0)?.trunc()),
        Func::round => {
            let (x, d) = (n(0)?, or(1, 0)?);
            if !(0..=22).contains(&d) {
                return fail(5);
            }
            // Halves go to the even side; the halves are those that 15 digits show.
            let s = number(x.abs(), 15);
            let y = match s.split_once('.').filter(|_| !s.contains('E')) {
                Some((_, p)) if p.len() > d as usize => {
                    let k = 10f64.powi(d);
                    let half = p.as_bytes()[d as usize] == b'5' && p.len() == d as usize + 1;
                    let v = x.abs() * k;
                    let r = if half { round_even(v.floor() + 0.5) } else { v.round() };
                    r / k
                }
                _ => x.abs(),
            };
            same(if x < 0.0 { -y } else { y })
        }
        Func::rnd => Val::Single(vm.rnd(if has(0) { Some(a[0].num()?) } else { None }) as f32),
        Func::randomize => { let x = if has(0) { a[0].num()? } else { vm.now().fract() * 86400.0 }; vm.randomize(x); Val::Empty }

        Func::now => Val::Date(vm.now()),
        Func::date => Val::Date(vm.now().floor()),
        Func::time => Val::Date(vm.now().fract()),
        Func::timer => Val::Single((vm.now().fract() * 86400.0) as f32),
        Func::year => Val::Int(ymd(date(0)?).0 as i16),
        Func::month => Val::Int(ymd(date(0)?).1 as i16),
        Func::day => Val::Int(ymd(date(0)?).2 as i16),
        Func::hour => Val::Int(hms(date(0)?).0 as i16),
        Func::minute => Val::Int(hms(date(0)?).1 as i16),
        Func::second => Val::Int(hms(date(0)?).2 as i16),
        Func::weekday => { let first = or(1, 1)?.max(1); Val::Int(((crate::format::weekday(date(0)?) - first).rem_euclid(7) + 1) as i16) }
        Func::weekdayname => {
            let (d, short, first) = (long(0)?, has(1) && a[1].truth()?, or(2, 1)?.max(1));
            if !(1..=7).contains(&d) {
                return fail(5);
            }
            let s = DAYS[((d + first - 2) % 7) as usize];
            if short { &s[..3] } else { s }.into()
        }
        Func::monthname => {
            let m = long(0)?;
            let s = MONTHS.get((m - 1) as usize).filter(|_| m > 0).ok_or_else(|| fault(5))?;
            if has(1) && a[1].truth()? { &s[..3] } else { s }.into()
        }
        Func::dateserial => Val::Date(date_serial(long(0)?, long(1)?, long(2)?).ok_or_else(|| fault(5))?),
        Func::timeserial => Val::Date((n(0)?.round() * 3600.0 + n(1)?.round() * 60.0 + n(2)?.round()) / 86400.0),
        Func::datevalue => Val::Date(match arg(0)? { Val::Str(s) => read_date(s).ok_or_else(|| fault(13))?, _ => date(0)? }.floor()),
        Func::timevalue => { let d = date(0)?; Val::Date(d - d.floor()) }
        Func::dateadd => {
            let (k, x, d) = (t(0)?.to_lowercase(), n(1)?, date(2)?);
            let x = if matches!(&k[..], "h" | "n" | "s") { x.trunc() } else { round_even(x) };
            let months = |m: f64| {
                let (y, mo, dd) = ymd(d);
                let last = ymd(serial(y, mo as i32 + m as i32 + 1, 0)).2;
                serial(y, mo as i32 + m as i32, dd.min(last) as i32) + (d - d.floor())
            };
            if x.abs() > 5e9 {
                return fail(5);
            }
            let r = match &k[..] { "yyyy" => months(x * 12.0), "q" => months(x * 3.0), "m" => months(x), "ww" => d + x * 7.0, "d" | "y" | "w" => d + x, "h" => d + x / 24.0, "n" => d + x / 1440.0, "s" => d + x / 86400.0, _ => return fail(5) };
            if !(-657434.0..2958466.0).contains(&r) {
                return fail(5);
            }
            Val::Date(if matches!(&k[..], "h" | "n" | "s") { (r * 86400.0).round() / 86400.0 } else { r })
        }
        Func::datediff => {
            let (k, x, y) = (t(0)?.to_lowercase(), date(1)?, date(2)?);
            let ((y0, m0, _), (y1, m1, _)) = (ymd(x), ymd(y));
            let sec = |n: f64| (n * 86400.0).round();
            let first = or(3, 1)?.max(1);
            let start = |d: f64| d.floor() - (crate::format::weekday(d) - first).rem_euclid(7) as f64;
            let r = match &k[..] {
                "yyyy" => (y1 - y0) as f64,
                "q" => ((y1 - y0) * 4 + (m1 as i32 - 1) / 3 - (m0 as i32 - 1) / 3) as f64,
                "m" => ((y1 - y0) * 12 + m1 as i32 - m0 as i32) as f64,
                "d" | "y" => y.floor() - x.floor(),
                "w" => ((y.floor() - x.floor()) / 7.0).trunc(),
                "ww" => (start(y) - start(x)) / 7.0,
                "h" => (sec(y) / 3600.0).floor() - (sec(x) / 3600.0).floor(),
                "n" => (sec(y) / 60.0).floor() - (sec(x) / 60.0).floor(),
                "s" => sec(y) - sec(x),
                _ => return fail(5),
            };
            Val::Double(r).to(&Type::Long)?
        }
        Func::datepart => {
            let (k, d) = (t(0)?.to_lowercase(), date(1)?);
            let (y, m, dd) = ymd(d);
            let (h, mi, s) = hms(d);
            Val::Int(match &k[..] { "yyyy" => y, "q" => (m as i32 - 1) / 3 + 1, "m" => m as i32, "d" => dd as i32, "y" => (d.floor() - serial(y, 1, 0)) as i32, "w" => (crate::format::weekday(d) - or(2, 1)?.max(1)).rem_euclid(7) + 1, "ww" => week(d, or(2, 1)?, or(3, 1)?) as i32, "h" => h as i32, "n" => mi as i32, "s" => s as i32, _ => return fail(5) } as i16)
        }

        Func::isnumeric => match arg(0)? { Val::Str(s) => parse(s).is_some(), Val::Empty => true, v => v.is_num() }.into(),
        Func::isempty => match &a[..] { [Val::Obj(o @ Obj::Range(_))] => matches!(vm.plain(Val::Obj(o.clone()))?, Val::Empty), [v] => matches!(v, Val::Empty), _ => return fail(450) }.into(),
        Func::isnull => matches!(a.first(), Some(Val::Null)).into(),
        Func::isdate => match a.first() { Some(Val::Date(_)) => true, Some(Val::Str(s)) => read_date(s).is_some(), _ => false }.into(),
        Func::isarray => match a.first() { Some(Val::Arr(_)) => true, Some(Val::Obj(Obj::Range(r))) => r.areas[0].size() > 1, _ => false }.into(),
        Func::isobject => matches!(a.first(), Some(Val::Obj(_))).into(),
        Func::iserror => match &a[..] { [Val::Obj(o)] => matches!(vm.plain(Val::Obj(o.clone()))?, Val::Err(_)), [v] => matches!(v, Val::Err(_)), _ => return fail(450) }.into(),
        Func::ismissing => matches!(a.first(), Some(Val::Missing)).into(),
        Func::typename => match a.first() { Some(Val::Obj(Obj::Inst(i))) => vm.prog.units[i.unit].name.clone(), Some(v) => v.type_name(), None => return fail(449) }.into(),
        Func::vartype => Val::Int(match a.first() { Some(Val::Obj(o @ Obj::Range(_))) => vm.plain(Val::Obj(o.clone()))?.var_type(), Some(v) => v.var_type(), None => return fail(449) } as i16),
        Func::ubound | Func::lbound => {
            let Val::Arr(x) = arg(0)? else { return fail(13) };
            let d = or(1, 1)?;
            let d = x.dims.get((d - 1) as usize).filter(|_| d > 0).ok_or_else(|| fault(9))?;
            Val::Long(if f == Func::ubound { d.1 } else { d.0 })
        }
        Func::array => Val::array(a, 0),
        Func::iif => { if a.len() != 3 { return fail(450) } let c = vm.plain(a[0].clone())?; if !matches!(c, Val::Null) && c.truth()? { a[1].clone() } else { a[2].clone() } }
        Func::choose => { let i = vm.plain(arg(0)?.clone())?.long()?; if i < 1 { Val::Null } else { a.get(i as usize).cloned().unwrap_or(Val::Null) } }
        Func::switch => {
            for p in a.chunks(2) {
                if p.len() < 2 {
                    return fail(5);
                }
                if vm.plain(p[0].clone())?.truth()? {
                    return Ok(p[1].clone());
                }
            }
            Val::Null
        }
        Func::rgb => constant("rgb", &a).filter(|_| (0..3).all(|i| long(i).is_ok_and(|v| v >= 0))).ok_or_else(|| fault(5))?,
        Func::qbcolor => Val::Long(*[0, 0x800000, 0x8000, 0x808000, 0x80, 0x800080, 0x8080, 0xC0C0C0, 0x808080, 0xFF0000, 0xFF00, 0xFFFF00, 0xFF, 0xFF00FF, 0xFFFF, 0xFFFFFF].get(long(0)? as usize).ok_or_else(|| fault(5))?),

        Func::msgbox => {
            let (s, k) = (t(0)?, or(1, 0)? & 7);
            let title = if has(2) { format!("[{}] ", t(2)?) } else { String::new() };
            vm.print(&format!("{title}{s}\n"));
            // Nobody is there to click: the answer goes the way of the first button.
            Val::Long(match k { 0 | 1 => 1, 2 => 3, 3 | 4 => 6, _ => 4 })
        }
        Func::inputbox => {
            let s = t(0)?;
            match vm.answers.pop_front() {
                Some(x) => x.into(),
                None => {
                    vm.note(format!("InputBox \"{s}\" had no answer (give one with --answer)"));
                    if has(2) { Val::Str(t(2)?) } else { "".into() }
                }
            }
        }
        Func::doevents => Val::Int(0),
        Func::beep => Val::Empty,
        Func::createobject | Func::getobject => return vm.create(&t(if f == Func::getobject && !has(0) { 1 } else { 0 })?.to_lowercase()),
        Func::callbyname => {
            let Val::Obj(o) = arg(0)? else { return fail(424) };
            let (o, k, m) = (o.clone(), long(2)?, Name::new(&t(1)?));
            let mut rest = a[3..].to_vec();
            if k & 12 != 0 {
                let v = rest.pop().ok_or_else(|| fault(449))?;
                crate::excel::put(vm, &o, &m, Args::of(rest), v, k & 8 != 0)?;
                return Ok(Val::Empty);
            }
            return crate::excel::get(vm, &o, &m, Args::of(rest));
        }
        Func::shell | Func::sendkeys | Func::appactivate | Func::setattr | Func::declared => return say(70, format!("{} is not allowed here: macros may not start programs or call into Windows", if f == Func::declared { t(0)?.to_string() } else { name.into() })),
        Func::environ => "".into(),

        Func::freefile => (1..512).find(|i| !vm.files.contains_key(i)).map(|i| Val::Int(i as i16)).ok_or_else(|| fault(67))?,
        Func::eof | Func::lof | Func::loc => {
            let x = vm.files.get(&long(0)?).ok_or_else(|| fault(52))?;
            match f { Func::eof => (x.at >= x.buf.len()).into(), Func::lof => x.buf.len().into(), _ => x.at.into() }
        }
        Func::input => {
            let k = long(0)?.max(0) as usize;
            let x = vm.files.get_mut(&long(1)?).ok_or_else(|| fault(52))?;
            let end = x.at + k;
            if end > x.buf.len() {
                return fail(62);
            }
            let s: String = x.buf[x.at..end].iter().map(|b| ansi(*b)).collect();
            x.at = end;
            s.into()
        }
        Func::curdir => vm.dir.as_ref().map_or_else(String::new, |path| shown(path)).into(),
        Func::chdir | Func::chdrive => Val::Empty,
        Func::dir => {
            if a.is_empty() {
                return Ok(vm.ui.listing.pop_front().unwrap_or_default().into());
            }
            let s = t(0)?.replace('/', "\\");
            let (d, p) = s.rsplit_once('\\').map_or(("".into(), s.clone()), |(d, p)| (format!("{d}\\"), p.into()));
            let folders = or(1, 0)? & 16 != 0;
            let p = if p.is_empty() { "*".to_string() } else { p }.replace("*.*", "*");
            let d = place(vm, if d.is_empty() { "." } else { &d })?;
            let mut l: Vec<String> = vm.disk.list(&d).iter().filter(|e| folders || vm.disk.is_file(e)).filter_map(|e| Some(e.file_name()?.to_string_lossy().into_owned())).filter(|n| like(n, &p, true)).collect();
            l.sort_by_key(|n| n.to_lowercase());
            vm.ui.listing = l.into();
            vm.ui.listing.pop_front().unwrap_or_default().into()
        }
        Func::kill => {
            let p = place(vm, &t(0)?)?;
            if t(0)?.contains(['*', '?']) {
                return say(5, "Kill takes one file at a time here");
            }
            vm.disk.remove(&p).or_else(io)?;
            Val::Empty
        }
        Func::mkdir => { let p = place(vm, &t(0)?)?; vm.disk.make_dir(&p).or_else(io)?; Val::Empty }
        Func::rmdir => { let p = place(vm, &t(0)?)?; vm.disk.remove_dir(&p).or_else(io)?; Val::Empty }
        Func::filecopy => { let (x, y) = (place(vm, &t(0)?)?, place(vm, &t(1)?)?); vm.disk.copy(&x, &y).or_else(io)?; Val::Empty }
        Func::name_as => { let (x, y) = (place(vm, &t(0)?)?, place(vm, &t(1)?)?); if vm.disk.exists(&y) { return fail(58) } vm.disk.rename(&x, &y).or_else(io)?; Val::Empty }
        Func::filelen => Val::Long(vm.disk.len(&place(vm, &t(0)?)?).or_else(io)? as i32),
        Func::getattr => { let p = place(vm, &t(0)?)?; Val::Int(if vm.disk.is_dir(&p) { 16 } else if vm.disk.is_file(&p) { 32 } else { return fail(53) }) },
        _ => return say(445, format!("{name} is not supported")),
    })
}
fn string_array(items: Vec<Val>) -> Val {
    Val::Arr(Rc::new(crate::value::Array { dims: vec![(0, items.len() as i32 - 1)], items, ty: Type::Str, fixed: false }))
}
pub fn io<T>(e: std::io::Error) -> Res<T> {
    use std::io::ErrorKind::*;
    match e.kind() { NotFound => fail(53), PermissionDenied => fail(70), AlreadyExists => fail(58), _ => say(75, "Path/File access error") }
}
pub fn shown(p: &std::path::Path) -> String {
    let s = p.display().to_string();
    s.strip_prefix(r"\\?\").map_or(s.clone(), |s| s.into())
}
/// A path of the macro, if it lies in the folder that is allowed.
pub fn place(vm: &Vm, p: &str) -> Res<PathBuf> {
    let Some(d) = &vm.dir else { return say(70, "files are off limits: allow a folder with --files FOLDER") };
    let p = if cfg!(windows) { p.to_string() } else { p.replace('\\', "/") };
    let full = d.join(p);
    // The file itself may not be there yet, its folder must, if only because the macro made it.
    let real = full.canonicalize().or_else(|_| {
        let Ok(inside) = full.strip_prefix(d) else {
            let name = full.file_name().ok_or(std::io::ErrorKind::NotFound)?;
            return full.parent().ok_or(std::io::ErrorKind::NotFound)?.canonicalize().map(|p| p.join(name));
        };
        let mut real = d.clone();
        for part in inside.components() {
            match part {
                std::path::Component::ParentDir => drop(real.pop()),
                std::path::Component::Normal(n) => real = real.join(n).canonicalize().unwrap_or_else(|_| real.join(n)),
                std::path::Component::CurDir => {}
                _ => return Err(std::io::ErrorKind::NotFound.into()),
            }
        }
        if real.starts_with(d) && !real.parent().is_some_and(|p| vm.disk.is_dir(p)) { Err(std::io::ErrorKind::NotFound.into()) } else { Ok(real) }
    });
    let real = real.or_else(|_| fail(76))?;
    // Colons after the drive open hidden streams.
    if !real.starts_with(d) || real.strip_prefix(d).is_ok_and(|r| r.to_string_lossy().contains(':')) || full.is_symlink() && !real.starts_with(d) {
        return say(70, format!("{} lies outside the folder that is allowed", full.display()));
    }
    Ok(real)
}
pub fn open(vm: &mut Vm, path: &str, mode: char, id: i32) -> Res<()> {
    if vm.files.contains_key(&id) {
        return fail(55);
    }
    if !(1..=511).contains(&id) {
        return fail(52);
    }
    let p = place(vm, path)?;
    let buf = match mode {
        'w' => {
            vm.disk.write(&p, &[]).or_else(io)?;
            vec![]
        }
        'a' if !vm.disk.exists(&p) => vec![],
        _ => vm.disk.read(&p).or_else(io)?,
    };
    vm.files.insert(id, OpenFile { mode, path: p, buf, at: 0 });
    Ok(())
}
pub fn close(vm: &mut Vm, id: i32) -> Res<()> {
    if let Some(f) = vm.files.remove(&id)
        && f.mode != 'r'
    {
        vm.disk.write(&f.path, &f.buf).or_else(io)?;
    }
    Ok(())
}
/// Input # and Line Input #.
pub fn input(vm: &mut Vm, id: i32, line: bool) -> Res<Val> {
    let f = vm.files.get_mut(&id).ok_or_else(|| fault(52))?;
    let b = &f.buf;
    if f.at >= b.len() {
        return fail(62);
    }
    let text = |b: &[u8]| b.iter().map(|b| ansi(*b)).collect::<String>();
    if line {
        let n = b[f.at..].iter().position(|c| matches!(c, b'\r' | b'\n')).unwrap_or(b.len() - f.at);
        let s = text(&b[f.at..f.at + n]);
        f.at += n + if b[f.at + n..].starts_with(b"\r\n") { 2 } else { 1 };
        return Ok(s.into());
    }
    while matches!(b.get(f.at), Some(b' ')) {
        f.at += 1;
    }
    let quoted = b.get(f.at) == Some(&b'"');
    let from = f.at + quoted as usize;
    let n = b[from.min(b.len())..].iter().position(|c| if quoted { *c == b'"' } else { matches!(c, b',' | b'\r' | b'\n') }).unwrap_or(b.len() - from.min(b.len()));
    let s = text(&b[from.min(b.len())..from + n]);
    f.at = from + n + quoted as usize;
    while matches!(b.get(f.at), Some(b' ')) {
        f.at += 1;
    }
    f.at += if b.get(f.at..).is_some_and(|b| b.starts_with(b"\r\n")) { 2 } else { 1 };
    if quoted {
        return Ok(s.into());
    }
    Ok(match s.trim() {
        "#TRUE#" => true.into(),
        "#FALSE#" => false.into(),
        "#NULL#" => Val::Null,
        "" => Val::Empty,
        x if x.starts_with('#') && x.ends_with('#') && x.len() > 1 => read_date(&x[1..x.len() - 1]).map_or(x.into(), Val::Date),
        x => match parse(x) { Some(n) if n.fract() == 0.0 && n.abs() < 32768.0 => Val::Int(n as i16), Some(n) if n.fract() == 0.0 && n.abs() < 2e9 => Val::Long(n as i32), Some(n) => n.into(), None => s.trim_end().into() },
    })
}

#[derive(Default)]
pub struct Regex {
    pub pattern: String,
    pub global: bool,
    pub fold: bool,
    pub lines: bool,
}
impl Regex {
    pub fn get(&self, n: N, a: &Args) -> Res<Val> {
        type Captures = Vec<Option<(usize, usize)>>;
        let run = |s: &[char]| -> Res<Vec<Captures>> {
            let Some(p) = crate::regex::Program::new(&self.pattern, self.fold, self.lines) else { return say(5017, "Syntax error in regular expression") };
            let (mut o, mut at) = (vec![], 0);
            while at <= s.len() && let Some(c) = p.find(s, at) {
                let (i, j) = c[0].unwrap();
                at = if j == i { j + 1 } else { j };
                o.push(c);
                if !self.global {
                    break;
                }
            }
            Ok(o)
        };
        let s: Vec<char> = if matches!(n, N::test | N::execute | N::replace) { a.need(0, "sourcestring")?.text()?.chars().collect() } else { vec![] };
        let part = |c: Option<(usize, usize)>| c.map_or(Val::Empty, |(i, j)| s[i..j].iter().collect::<String>().into());
        Ok(match n {
            N::pattern => self.pattern.as_str().into(),
            N::global => self.global.into(),
            N::ignorecase => self.fold.into(),
            N::multiline => self.lines.into(),
            N::test => (!run(&s)?.is_empty()).into(),
            N::execute => {
                let list = |kind, items| Val::Obj(Obj::Coll(Rc::new(RefCell::new(Coll { items, kind, base: 0 }))));
                let l = run(&s)?.into_iter().map(|c| {
                    let (i, j) = c[0].unwrap();
                    let sub = c[1..].iter().map(|c| (None, part(*c))).collect();
                    (None, list("Match", vec![(Some("value".into()), part(c[0])), (Some("firstindex".into()), i.into()), (Some("length".into()), (j - i).into()), (Some("submatches".into()), list("SubMatches", sub))]))
                });
                list("MatchCollection", l.collect())
            }
            N::replace => {
                let with: Vec<char> = a.need(1, "replacevar")?.text()?.chars().collect();
                let (mut o, mut at) = (String::new(), 0);
                for c in run(&s)? {
                    let (i, j) = c[0].unwrap();
                    o.extend(&s[at..i]);
                    let mut k = 0;
                    while k < with.len() {
                        if with[k] == '$' && k + 1 < with.len() {
                            let d = with[k + 1];
                            if let Some(g) = d.to_digit(10).filter(|g| *g > 0 && (*g as usize) < c.len()) {
                                // $10 where there are that many
                                let two = with.get(k + 2).and_then(|e| e.to_digit(10)).map(|e| g * 10 + e).filter(|g| (*g as usize) < c.len());
                                o += &part(c[two.unwrap_or(g) as usize]).text()?;
                                k += 2 + two.is_some() as usize;
                                continue;
                            }
                            if d == '&' || d == '$' {
                                if d == '&' { o.extend(&s[i..j]) } else { o.push('$') }
                                k += 2;
                                continue;
                            }
                        }
                        o.push(with[k]);
                        k += 1;
                    }
                    at = j;
                }
                o.extend(&s[at..]);
                o.into()
            }
            _ => return fail(438),
        })
    }
}

/// FileSystemObject.
pub fn fso(vm: &mut Vm, n: N, a: &Args) -> Res<Val> {
    let t = |i: usize| -> Res<String> { Ok(a.need(i, "")?.text()?.replace('/', "\\")) };
    let file = |s: &str| s.trim_end_matches('\\').rsplit('\\').next().unwrap_or("").to_string();
    let mut start = |mode: char, p: &str| -> Res<Val> {
        let id = (300..511).find(|i| !vm.files.contains_key(i)).ok_or_else(|| fault(67))?;
        open(vm, p, mode, id)?;
        Ok(Val::Obj(Obj::Stream(id)))
    };
    Ok(match n {
        N::createtextfile => start('w', &t(0)?)?,
        N::opentextfile => start(match a.long(1, "iomode", 1)? { 2 => 'w', 8 => 'a', _ => 'r' }, &t(0)?)?,
        N::fileexists => place(vm, &t(0)?).is_ok_and(|p| vm.disk.is_file(&p)).into(),
        N::folderexists => place(vm, &t(0)?).is_ok_and(|p| vm.disk.is_dir(&p)).into(),
        N::getfilename => file(&t(0)?).into(),
        N::getextensionname => file(&t(0)?).rsplit_once('.').map_or("", |x| x.1).into(),
        N::getbasename => { let f = file(&t(0)?); f.rsplit_once('.').map_or(&f[..], |x| x.0).into() }
        N::getparentfoldername => t(0)?.trim_end_matches('\\').rsplit_once('\\').map_or("", |x| x.0).into(),
        N::buildpath => format!("{}\\{}", t(0)?.trim_end_matches('\\'), t(1)?).into(),
        N::deletefile => { let p = place(vm, &t(0)?)?; vm.disk.remove(&p).or_else(io)?; Val::Empty }
        N::createfolder => { let p = place(vm, &t(0)?)?; vm.disk.make_dir(&p).or_else(io)?; Val::Empty }
        N::copyfile => { let (x, y) = (place(vm, &t(0)?)?, place(vm, &t(1)?)?); vm.disk.copy(&x, &y).or_else(io)?; Val::Empty }
        _ => return fail(438),
    })
}
pub fn stream(vm: &mut Vm, id: i32, n: N, a: &Args) -> Res<Val> {
    if matches!(n, N::readline) {
        return input(vm, id, true);
    }
    if n == N::close {
        return close(vm, id).map(|_| Val::Empty);
    }
    let t = a.get(0, "text").map_or(Ok("".into()), |v| v.text())?;
    let f = vm.files.get_mut(&id).ok_or_else(|| fault(52))?;
    Ok(match n {
        N::write => { f.buf.extend(bytes(&t)); Val::Empty }
        N::writeline => { f.buf.extend(bytes(&t)); f.buf.extend(b"\r\n"); Val::Empty }
        N::writeblanklines => { (0..a.need(0, "lines")?.long()?.clamp(0, 100_000)).for_each(|_| f.buf.extend(b"\r\n")); Val::Empty }
        N::readall => { let s: String = f.buf[f.at.min(f.buf.len())..].iter().map(|b| ansi(*b)).collect(); f.at = f.buf.len(); s.into() }
        N::atendofstream => (f.at >= f.buf.len()).into(),
        _ => return fail(438),
    })
}
/// a + b for ArrayList's Sort and the like.
pub fn before(a: &Val, b: &Val) -> std::cmp::Ordering {
    match binary(crate::value::Op::Lt, a, b, false) { Ok(Val::Bool(true)) => std::cmp::Ordering::Less, _ => match binary(crate::value::Op::Eq, a, b, false) { Ok(Val::Bool(true)) => std::cmp::Ordering::Equal, _ => std::cmp::Ordering::Greater } }
}
