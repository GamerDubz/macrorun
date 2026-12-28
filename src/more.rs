//! More worksheet functions: distributions, statistics, finance, engineering, and those that give blocks.

use crate::book::Area;
use crate::calc::{
    self, At, DIV0, Fx, Grid, Lam, NA, NAME, NUM, R, REF, UNKNOWN, VALUE, X, plain, single, text,
    truth,
};
use crate::format::weekday;
use crate::names::F;
use crate::run::Vm;
use crate::value::Val;
use std::f64::consts::PI;
use std::rc::Rc;

const CALC: i32 = 2050;

/// Functions that take one value for each argument, so that blocks go through cell by cell.
pub fn each_cell(f: F) -> bool {
    matches!(
        f,
        F::acot
            | F::acoth
            | F::asinh
            | F::acosh
            | F::atanh
            | F::cot
            | F::coth
            | F::csc
            | F::csch
            | F::sec
            | F::sech
            | F::sqrtpi
            | F::factdouble
            | F::combina
            | F::permutationa
            | F::arabic
            | F::roman
            | F::base
            | F::decimal
            | F::bitlshift
            | F::bitrshift
            | F::ceiling_precise
            | F::floor_precise
            | F::iso_ceiling
            | F::delta
            | F::gestep
            | F::erf
            | F::erf_precise
            | F::erfc
            | F::erfc_precise
            | F::gamma
            | F::gammaln
            | F::gammaln_precise
            | F::gauss
            | F::phi
            | F::fisher
            | F::fisherinv
            | F::standardize
            | F::norm_inv
            | F::norminv
            | F::normdist
            | F::lognorm_dist
            | F::lognorm_inv
            | F::loginv
            | F::lognormdist
            | F::expon_dist
            | F::expondist
            | F::weibull_dist
            | F::weibull
            | F::poisson_dist
            | F::poisson
            | F::binom_dist
            | F::binomdist
            | F::binom_inv
            | F::critbinom
            | F::binom_dist_range
            | F::negbinom_dist
            | F::negbinomdist
            | F::hypgeom_dist
            | F::hypgeomdist
            | F::gamma_dist
            | F::gammadist
            | F::gamma_inv
            | F::gammainv
            | F::beta_dist
            | F::betadist
            | F::beta_inv
            | F::betainv
            | F::chisq_dist
            | F::chisq_dist_rt
            | F::chidist
            | F::chisq_inv
            | F::chisq_inv_rt
            | F::chiinv
            | F::t_dist
            | F::t_dist_2t
            | F::t_dist_rt
            | F::tdist
            | F::t_inv
            | F::t_inv_2t
            | F::tinv
            | F::f_dist
            | F::f_dist_rt
            | F::fdist
            | F::f_inv
            | F::f_inv_rt
            | F::finv
            | F::confidence
            | F::confidence_norm
            | F::confidence_t
            | F::effect
            | F::nominal
            | F::db
            | F::ddb
            | F::syd
            | F::vdb
            | F::cumipmt
            | F::cumprinc
            | F::rri
            | F::pduration
            | F::ispmt
            | F::dollarde
            | F::dollarfr
            | F::valuetotext
            | F::bin2hex
            | F::bin2oct
            | F::dec2oct
            | F::hex2bin
            | F::hex2oct
            | F::oct2bin
            | F::oct2dec
            | F::oct2hex
            | F::convert
            | F::regextest
            | F::regexreplace
            | F::encodeurl
            | F::lenb
    )
}

/// Functions of the old Analysis ToolPak.
pub fn from_pack(f: F) -> bool {
    matches!(
        f,
        F::edate
            | F::eomonth
            | F::weeknum
            | F::yearfrac
            | F::networkdays
            | F::workday
            | F::networkdays_intl
            | F::workday_intl
            | F::isodd
            | F::iseven
            | F::quotient
            | F::mround
            | F::dec2bin
            | F::dec2hex
            | F::dec2oct
            | F::bin2dec
            | F::bin2hex
            | F::bin2oct
            | F::hex2bin
            | F::hex2dec
            | F::hex2oct
            | F::oct2bin
            | F::oct2dec
            | F::oct2hex
            | F::convert
            | F::delta
            | F::gestep
            | F::erf
            | F::erfc
            | F::erf_precise
            | F::erfc_precise
            | F::sqrtpi
            | F::factdouble
            | F::randbetween
            | F::effect
            | F::nominal
            | F::cumipmt
            | F::cumprinc
            | F::dollarde
            | F::dollarfr
    )
}
/// The rate nearest to a guess at which something is worth nothing.
pub fn rate(guess: f64, worth: impl Fn(f64) -> f64) -> R<f64> {
    let steps: Vec<f64> = (0..400)
        .map(|i| -0.999 + 1.05f64.powi(i) * 0.001)
        .filter(|r| *r < 1e6)
        .collect();
    let hit = steps
        .windows(2)
        .filter(|w| worth(w[0]) * worth(w[1]) <= 0.0)
        .min_by(|a, b| (a[0] - guess).abs().total_cmp(&(b[0] - guess).abs()))
        .ok_or(NUM)?;
    let (mut lo, mut hi) = (hit[0], hit[1]);
    let up = worth(lo) < worth(hi);
    for _ in 0..200 {
        let m = (lo + hi) / 2.0;
        if (worth(m) < 0.0) == up {
            lo = m
        } else {
            hi = m
        }
    }
    Ok((lo + hi) / 2.0)
}

/// Arguments that are one value each while others are blocks: a list there gives a list of answers.
pub fn listed(f: F, n: usize) -> Vec<usize> {
    match f {
        F::large
        | F::small
        | F::percentile
        | F::percentile_inc
        | F::percentile_exc
        | F::quartile
        | F::quartile_inc
        | F::quartile_exc
        | F::percentrank
        | F::percentrank_inc
        | F::percentrank_exc => vec![1],
        F::rank | F::rank_eq | F::rank_avg => vec![0, 2],
        F::vlookup | F::hlookup => vec![0, 2],
        F::match_ | F::xmatch | F::xlookup | F::lookup | F::forecast | F::forecast_linear => {
            vec![0]
        }
        F::index => vec![1, 2],
        F::networkdays | F::workday | F::networkdays_intl | F::workday_intl => vec![0, 1],
        F::textbefore | F::textafter | F::textsplit => vec![0],
        F::sumif | F::averageif | F::countif => vec![1],
        F::countifs => (0..n).filter(|i| i % 2 == 1).collect(),
        F::sumifs | F::averageifs | F::maxifs | F::minifs => {
            (1..n).filter(|i| i % 2 == 0).collect()
        }
        F::type_ => vec![],
        _ => vec![],
    }
}

// ---- Special functions ----

/// The logarithm of the gamma function, for x > 0.
fn lgam(x: f64) -> f64 {
    const C: [f64; 14] = [
        57.15623566586292,
        -59.59796035547549,
        14.136097974741746,
        -0.4919138160976202,
        3.399464998481189e-05,
        4.652362892704858e-05,
        -9.837447530487956e-05,
        0.0001580887032249125,
        -0.00021026444172410488,
        0.00021743961811521265,
        -0.0001643181065367639,
        8.441822398385275e-05,
        -2.6190838401581408e-05,
        3.6899182659531625e-06,
    ];
    let t = x + 5.2421875;
    let s = C
        .iter()
        .enumerate()
        .fold(0.9999999999999971, |s, (i, c)| s + c / (x + 1.0 + i as f64));
    (x + 0.5) * t.ln() - t + (2.5066282746310005 * s / x).ln()
}
fn gamma(x: f64) -> f64 {
    if x == x.floor() && (1.0..=171.0).contains(&x) {
        return (2..x as u32).map(f64::from).product();
    }
    if x < 0.5 {
        PI / ((PI * x).sin() * gamma(1.0 - x))
    } else {
        lgam(x).exp()
    }
}
/// The part of the gamma function up to x, and the rest of it.
fn gamma_parts(a: f64, x: f64) -> (f64, f64) {
    if x <= 0.0 {
        return (0.0, 1.0);
    }
    let k = (a * x.ln() - x - lgam(a)).exp();
    if x < a + 1.0 {
        let (mut t, mut s, mut n) = (1.0 / a, 1.0 / a, a);
        while t > s * 1e-17 {
            n += 1.0;
            t *= x / n;
            s += t;
        }
        return (s * k, 1.0 - s * k);
    }
    let tiny = 1e-300;
    let mut b = x + 1.0 - a;
    let (mut c, mut d) = (1.0 / tiny, 1.0 / b);
    let mut h = d;
    for i in 1..10_000 {
        let an = -(i as f64) * (i as f64 - a);
        b += 2.0;
        d = 1.0 / nonzero(an * d + b);
        c = nonzero(b + an / c);
        h *= d * c;
        if (d * c - 1.0).abs() < 1e-16 {
            break;
        }
    }
    (1.0 - h * k, h * k)
}
fn nonzero(x: f64) -> f64 {
    if x.abs() < 1e-300 { 1e-300 } else { x }
}
/// The part of the beta function up to x.
fn beta_part(a: f64, b: f64, x: f64) -> f64 {
    if x <= 0.0 || x >= 1.0 {
        return if x <= 0.0 { 0.0 } else { 1.0 };
    }
    if x > (a + 1.0) / (a + b + 2.0) {
        return 1.0 - beta_part(b, a, 1.0 - x);
    }
    let k = (lgam(a + b) - lgam(a) - lgam(b) + a * x.ln() + b * (-x).ln_1p()).exp();
    let (mut c, mut d) = (1.0, 1.0 / nonzero(1.0 - (a + b) * x / (a + 1.0)));
    let mut h = d;
    for m in 1..10_000 {
        let m = m as f64;
        for e in [
            m * (b - m) * x / ((a + 2.0 * m - 1.0) * (a + 2.0 * m)),
            -(a + m) * (a + b + m) * x / ((a + 2.0 * m) * (a + 2.0 * m + 1.0)),
        ] {
            d = 1.0 / nonzero(1.0 + e * d);
            c = nonzero(1.0 + e / c);
            h *= d * c;
        }
        if (d * c - 1.0).abs() < 1e-16 {
            break;
        }
    }
    k * h / a
}
fn t_below(x: f64, n: f64) -> f64 {
    let p = beta_part(n / 2.0, 0.5, n / (n + x * x)) / 2.0;
    if x > 0.0 { 1.0 - p } else { p }
}
/// Both tails of Student's t.
fn t_tails(x: f64, n: f64) -> f64 {
    beta_part(n / 2.0, 0.5, n / (n + x * x))
}
fn f_above(x: f64, a: f64, b: f64) -> f64 {
    beta_part(b / 2.0, a / 2.0, b / (b + a * x))
}
fn choose_ln(n: f64, k: f64) -> f64 {
    lgam(n + 1.0) - lgam(k + 1.0) - lgam(n - k + 1.0)
}
/// Where a rising function reaches p.
fn solve(p: f64, mut lo: f64, mut hi: f64, f: impl Fn(f64) -> f64) -> f64 {
    while hi < 1e300 && f(hi) < p {
        lo = hi;
        hi *= 2.0;
    }
    for _ in 0..1100 {
        let m = lo + (hi - lo) / 2.0;
        if m == lo || m == hi {
            break;
        }
        if f(m) < p { lo = m } else { hi = m }
    }
    lo + (hi - lo) / 2.0
}
fn normal(x: f64) -> f64 {
    (-x * x / 2.0).exp() / (2.0 * PI).sqrt()
}
/// The place on the bell curve that has p below it.
fn bell_at(p: f64) -> f64 {
    if p > 0.5 {
        return -bell_at(1.0 - p);
    }
    let y = solve(-p, 0.0, 1.0, |x| -calc::bell(-x));
    // One step more, for the last digits.
    let e = calc::bell(-y) - p;
    -(y + e / normal(y).max(1e-300))
}
fn below_t(p: f64, n: f64) -> f64 {
    if p < 0.5 {
        -below_t(1.0 - p, n)
    } else if p == 0.5 {
        0.0
    } else {
        let q = 2.0 * (1.0 - p);
        solve(-q, 0.0, 1.0, |x| -t_tails(x, n))
    }
}

const MONTHS_OFF: [[bool; 7]; 7] = {
    // Days off for the weekend numbers 1 to 7, Monday first.
    let mut o = [[false; 7]; 7];
    let mut i = 0;
    while i < 7 {
        o[i][(i + 5) % 7] = true;
        o[i][(i + 6) % 7] = true;
        i += 1;
    }
    o
};

/// Functions of single values.
pub fn scalar(_vm: &mut Vm, f: F, a: &[Val]) -> R<Val> {
    let has = |i: usize| a.get(i).is_some_and(|v| !matches!(v, Val::Missing));
    let n = |i: usize| calc::num(a.get(i).ok_or(VALUE)?);
    let or = |i: usize, d: f64| if has(i) { calc::num(&a[i]) } else { Ok(d) };
    let t = |i: usize| text(a.get(i).ok_or(VALUE)?);
    let yes = |i: usize| truth(a.get(i).ok_or(VALUE)?);
    let need = |ok: bool| if ok { Ok(()) } else { Err(NUM) };
    let base = |s: &str, base: u32, digits: usize| -> R<i64> {
        need(s.len() <= 10)?;
        let v = if s.is_empty() {
            0
        } else {
            i64::from_str_radix(s, base).or(Err(NUM))?
        };
        need(v >= 0)?;
        let top = (base as i64).pow(digits as u32);
        Ok(if v >= top / 2 { v - top } else { v })
    };
    let shown = |v: i64, base: i64, digits: u32, places: Option<f64>, lo: i64, hi: i64| -> R<Val> {
        need((lo..=hi).contains(&v))?;
        let v = if v < 0 { v + base.pow(digits) } else { v };
        let s = match base {
            2 => format!("{v:b}"),
            8 => format!("{v:o}"),
            _ => format!("{v:X}"),
        };
        Ok(match places {
            Some(p) if s.len() < 10 || v < base.pow(digits) / 2 => {
                need(p.trunc() >= s.len() as f64 && p < 11.0)?;
                format!("{s:0>w$}", w = p as usize)
            }
            _ => s,
        }
        .into())
    };
    let places = if has(1) { Some(n(1)) } else { None };
    calc::fine(match f {
        F::acot => PI / 2.0 - n(0)?.atan(),
        F::acoth => {
            let x = n(0)?;
            need(x.abs() > 1.0)?;
            (1.0 / x).atanh()
        }
        F::asinh => {
            let x = n(0)?;
            let y = x.abs();
            (y + (y * y + 1.0).sqrt()).ln().copysign(x)
        }
        F::acosh => {
            let x = n(0)?;
            need(x >= 1.0)?;
            x.acosh()
        }
        F::atanh => {
            let x = n(0)?;
            need(x.abs() < 1.0)?;
            x.atanh()
        }
        F::cot | F::coth | F::csc | F::csch => {
            let x = n(0)?;
            if x == 0.0 {
                return Err(DIV0);
            }
            1.0 / match f {
                F::cot => x.tan(),
                F::coth => x.tanh(),
                F::csc => x.sin(),
                _ => x.sinh(),
            }
        }
        F::sec => 1.0 / n(0)?.cos(),
        F::sech => 1.0 / n(0)?.cosh(),
        F::sqrtpi => (n(0)? * PI).sqrt(),
        F::factdouble => {
            let x = n(0)?.trunc();
            need(x >= -1.0)?;
            (0..)
                .map(|i| x - 2.0 * i as f64)
                .take_while(|v| *v > 1.0)
                .take(400)
                .product()
        }
        F::combina | F::permutationa => {
            let (x, k) = (n(0)?.trunc(), n(1)?.trunc());
            need(x >= 0.0 && k >= 0.0 && (x > 0.0 || k == 0.0) && k < 1e6)?;
            if f == F::permutationa {
                x.powf(k)
            } else {
                (1..=k as u32)
                    .fold(1.0, |a, i| a * (x - 1.0 + i as f64) / i as f64)
                    .round()
            }
        }
        F::arabic => {
            let s = t(0)?.trim().to_uppercase();
            let (sign, s) = s.strip_prefix('-').map_or((1.0, &s[..]), |s| (-1.0, s));
            let v: Vec<f64> = s
                .chars()
                .map(|c| {
                    Ok([1.0, 5.0, 10.0, 50.0, 100.0, 500.0, 1000.0]
                        ["IVXLCDM".find(c).ok_or(VALUE)?])
                })
                .collect::<R<_>>()?;
            sign * v
                .iter()
                .enumerate()
                .map(|(i, x)| {
                    if v[i + 1..].iter().any(|y| y > x) {
                        -x
                    } else {
                        *x
                    }
                })
                .sum::<f64>()
        }
        F::roman => {
            return roman(
                n(0)?.trunc(),
                if let Some(Val::Bool(b)) = a.get(1) {
                    if *b { 0 } else { 4 }
                } else {
                    or(1, 0.0)? as usize
                },
            );
        }
        F::base => {
            let (x, b, w) = (n(0)?.trunc(), n(1)?.trunc(), or(2, 0.0)?.trunc());
            need(
                (0.0..9007199254740992.0).contains(&x)
                    && (2.0..=36.0).contains(&b)
                    && (0.0..256.0).contains(&w),
            )?;
            let (mut v, mut o) = (x as u64, vec![]);
            while v > 0 || o.is_empty() {
                o.push(
                    char::from_digit((v % b as u64) as u32, 36)
                        .unwrap()
                        .to_ascii_uppercase(),
                );
                v /= b as u64;
            }
            o.resize(o.len().max(w as usize), '0');
            return Ok(o.into_iter().rev().collect::<String>().into());
        }
        F::decimal => {
            let (s, b) = (t(0)?, n(1)?.trunc());
            need((2.0..=36.0).contains(&b))?;
            let mut v = 0.0;
            for c in s.trim().chars() {
                v = v * b + c.to_digit(b as u32).ok_or(NUM)? as f64;
            }
            v
        }
        F::bitlshift | F::bitrshift => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need((0.0..281474976710656.0).contains(&x) && x.fract() == 0.0 && k.abs() <= 53.0)?;
            let y = (x * 2f64.powi(if f == F::bitlshift { k } else { -k } as i32)).floor();
            need(y < 281474976710656.0)?;
            y
        }
        F::ceiling_precise | F::iso_ceiling | F::floor_precise => {
            let (x, m) = (n(0)?, or(1, 1.0)?.abs());
            if m == 0.0 {
                return Ok(0.0.into());
            }
            let q = x / m;
            let q = if (q - q.round()).abs() < 1e-12 * q.abs().max(1.0) {
                q.round()
            } else {
                q
            };
            m * if f == F::floor_precise {
                q.floor()
            } else {
                q.ceil()
            }
        }
        F::delta => (n(0)? == or(1, 0.0)?) as u8 as f64,
        F::gestep => (n(0)? >= or(1, 0.0)?) as u8 as f64,
        F::erf | F::erf_precise => {
            let e = |x: f64| gamma_parts(0.5, x * x).0.copysign(x);
            if f == F::erf && has(1) {
                e(n(1)?) - e(n(0)?)
            } else {
                e(n(0)?)
            }
        }
        F::erfc | F::erfc_precise => {
            let x = n(0)?;
            let (p, q) = gamma_parts(0.5, x * x);
            if x < 0.0 { 1.0 + p } else { q }
        }
        F::gamma => {
            let x = n(0)?;
            need(x > 0.0 || x.fract() != 0.0)?;
            gamma(x)
        }
        F::gammaln | F::gammaln_precise => {
            let x = n(0)?;
            need(x > 0.0)?;
            if x == 1.0 || x == 2.0 { 0.0 } else { lgam(x) }
        }
        F::gauss => calc::bell(n(0)?) - 0.5,
        F::phi => normal(n(0)?),
        F::fisher => {
            let x = n(0)?;
            need(x.abs() < 1.0)?;
            x.atanh()
        }
        F::fisherinv => n(0)?.tanh(),
        F::standardize => {
            need(n(2)? > 0.0)?;
            (n(0)? - n(1)?) / n(2)?
        }
        F::norm_inv | F::norminv => {
            let (p, s) = (n(0)?, n(2)?);
            need(p > 0.0 && p < 1.0 && s > 0.0)?;
            n(1)? + s * bell_at(p)
        }
        F::normdist => {
            let s = n(2)?;
            need(s > 0.0)?;
            let x = (n(0)? - n(1)?) / s;
            if yes(3)? {
                calc::bell(x)
            } else {
                normal(x) / s
            }
        }
        F::lognorm_dist | F::lognormdist => {
            let (x, m, s) = (n(0)?, n(1)?, n(2)?);
            need(x > 0.0 && s > 0.0)?;
            let z = (x.ln() - m) / s;
            if f == F::lognormdist || yes(3)? {
                calc::bell(z)
            } else {
                normal(z) / (x * s)
            }
        }
        F::lognorm_inv | F::loginv => {
            let (p, s) = (n(0)?, n(2)?);
            need(p > 0.0 && p < 1.0 && s > 0.0)?;
            (n(1)? + s * bell_at(p)).exp()
        }
        F::expon_dist | F::expondist => {
            let (x, l) = (n(0)?, n(1)?);
            need(x >= 0.0 && l > 0.0)?;
            if yes(2)? {
                -(-l * x).exp_m1()
            } else {
                l * (-l * x).exp()
            }
        }
        F::weibull_dist | F::weibull => {
            let (x, p, b) = (n(0)?, n(1)?, n(2)?);
            need(x >= 0.0 && p > 0.0 && b > 0.0)?;
            let k = (x / b).powf(p);
            if yes(3)? {
                -(-k).exp_m1()
            } else {
                p / b * (x / b).powf(p - 1.0) * (-k).exp()
            }
        }
        F::poisson_dist | F::poisson => {
            let (k, m) = (n(0)?.trunc(), n(1)?);
            need(k >= 0.0 && m >= 0.0)?;
            if yes(2)? {
                gamma_parts(k + 1.0, m).1
            } else if m == 0.0 {
                (k == 0.0) as u8 as f64
            } else {
                (k * m.ln() - m - lgam(k + 1.0)).exp()
            }
        }
        F::binom_dist | F::binomdist => {
            let (k, m, p) = (n(0)?.trunc(), n(1)?.trunc(), n(2)?);
            need(k >= 0.0 && k <= m && (0.0..=1.0).contains(&p))?;
            if yes(3)? {
                binom_below(k, m, p)
            } else {
                binom(k, m, p)
            }
        }
        F::binom_dist_range => {
            let (m, p, k) = (n(0)?.trunc(), n(1)?, n(2)?.trunc());
            let k2 = or(3, k)?.trunc();
            need(k >= 0.0 && k <= k2 && k2 <= m && (0.0..=1.0).contains(&p) && m < 1e7)?;
            (k as u64..=k2 as u64).map(|k| binom(k as f64, m, p)).sum()
        }
        F::binom_inv | F::critbinom => {
            let (m, p, q) = (n(0)?.trunc(), n(1)?, n(2)?);
            need((0.0..1e7).contains(&m) && p > 0.0 && p < 1.0 && q > 0.0 && q < 1.0)?;
            let mut sum = 0.0;
            (0..=m as u64)
                .map(|k| k as f64)
                .find(|k| {
                    sum += binom(*k, m, p);
                    sum >= q
                })
                .unwrap_or(m)
        }
        F::negbinom_dist | F::negbinomdist => {
            let (k, s, p) = (n(0)?.trunc(), n(1)?.trunc(), n(2)?);
            need(k >= 0.0 && s >= 1.0 && p > 0.0 && p < 1.0)?;
            if f == F::negbinom_dist && yes(3)? {
                beta_part(s, k + 1.0, p)
            } else {
                (choose_ln(k + s - 1.0, k) + s * p.ln() + k * (-p).ln_1p()).exp()
            }
        }
        F::hypgeom_dist | F::hypgeomdist => {
            let (k, m, s, all) = (n(0)?.trunc(), n(1)?.trunc(), n(2)?.trunc(), n(3)?.trunc());
            need(
                k >= 0.0
                    && m > 0.0
                    && m <= all
                    && s > 0.0
                    && s <= all
                    && k <= m.min(s)
                    && k >= m - all + s
                    && m < 1e7,
            )?;
            let one = |k: f64| {
                if k < m - all + s {
                    0.0
                } else {
                    (choose_ln(s, k) + choose_ln(all - s, m - k) - choose_ln(all, m)).exp()
                }
            };
            if f == F::hypgeom_dist && yes(4)? {
                (0..=k as u64).map(|k| one(k as f64)).sum()
            } else {
                one(k)
            }
        }
        F::gamma_dist | F::gammadist => {
            let (x, a, b) = (n(0)?, n(1)?, n(2)?);
            need(x >= 0.0 && a > 0.0 && b > 0.0)?;
            if yes(3)? {
                gamma_parts(a, x / b).0
            } else {
                need(x > 0.0 || a >= 1.0)?;
                if x == 0.0 {
                    if a == 1.0 { 1.0 / b } else { 0.0 }
                } else {
                    ((a - 1.0) * (x / b).ln() - x / b - lgam(a)).exp() / b
                }
            }
        }
        F::gamma_inv | F::gammainv => {
            let (p, a, b) = (n(0)?, n(1)?, n(2)?);
            need((0.0..1.0).contains(&p) && a > 0.0 && b > 0.0)?;
            if p == 0.0 {
                0.0
            } else {
                b * solve(p, 0.0, 1.0, |x| gamma_parts(a, x).0)
            }
        }
        F::beta_dist | F::betadist => {
            let k = (f == F::beta_dist) as usize;
            let (x, a, b, lo, hi) = (n(0)?, n(1)?, n(2)?, or(3 + k, 0.0)?, or(4 + k, 1.0)?);
            need(a > 0.0 && b > 0.0 && lo < hi && (lo..=hi).contains(&x))?;
            let z = (x - lo) / (hi - lo);
            if k == 0 || yes(3)? {
                beta_part(a, b, z)
            } else {
                need((z > 0.0 || a >= 1.0) && (z < 1.0 || b >= 1.0))?;
                (lgam(a + b) - lgam(a) - lgam(b)).exp() * z.powf(a - 1.0) * (1.0 - z).powf(b - 1.0)
                    / (hi - lo)
            }
        }
        F::beta_inv | F::betainv => {
            let (p, a, b, lo, hi) = (n(0)?, n(1)?, n(2)?, or(3, 0.0)?, or(4, 1.0)?);
            need(p > 0.0 && p < 1.0 && a > 0.0 && b > 0.0 && lo < hi)?;
            lo + (hi - lo) * solve(p, 0.0, 1.0, |x| beta_part(a, b, x))
        }
        F::chisq_dist => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need(x >= 0.0 && k >= 1.0)?;
            if yes(2)? {
                gamma_parts(k / 2.0, x / 2.0).0
            } else if x == 0.0 {
                need(k > 1.0)?;
                if k == 2.0 { 0.5 } else { 0.0 }
            } else {
                ((k / 2.0 - 1.0) * (x / 2.0).ln() - x / 2.0 - lgam(k / 2.0)).exp() / 2.0
            }
        }
        F::chisq_dist_rt | F::chidist => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need(x >= 0.0 && k >= 1.0)?;
            gamma_parts(k / 2.0, x / 2.0).1
        }
        F::chisq_inv => {
            let (p, k) = (n(0)?, n(1)?.trunc());
            need((0.0..1.0).contains(&p) && k >= 1.0)?;
            if p == 0.0 {
                0.0
            } else {
                2.0 * solve(p, 0.0, 1.0, |x| gamma_parts(k / 2.0, x).0)
            }
        }
        F::chisq_inv_rt | F::chiinv => {
            let (p, k) = (n(0)?, n(1)?.trunc());
            need(p > 0.0 && p <= 1.0 && k >= 1.0)?;
            if p == 1.0 {
                0.0
            } else {
                2.0 * solve(-p, 0.0, 1.0, |x| -gamma_parts(k / 2.0, x).1)
            }
        }
        F::t_dist => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need(k >= 1.0)?;
            if yes(2)? {
                t_below(x, k)
            } else {
                (lgam((k + 1.0) / 2.0) - lgam(k / 2.0)).exp() / (k * PI).sqrt()
                    * (1.0 + x * x / k).powf(-(k + 1.0) / 2.0)
            }
        }
        F::t_dist_2t => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need(x >= 0.0 && k >= 1.0)?;
            t_tails(x, k)
        }
        F::t_dist_rt => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need(k >= 1.0)?;
            t_below(-x, k)
        }
        F::tdist => {
            let (x, k, w) = (n(0)?, n(1)?.trunc(), n(2)?.trunc());
            need(x >= 0.0 && k >= 1.0 && (w == 1.0 || w == 2.0))?;
            t_tails(x, k) * w / 2.0
        }
        F::t_inv => {
            let (p, k) = (n(0)?, n(1)?.trunc());
            need(p > 0.0 && p < 1.0 && k >= 1.0)?;
            below_t(p, k)
        }
        F::t_inv_2t | F::tinv => {
            let (p, k) = (n(0)?, n(1)?.trunc());
            need(p > 0.0 && p <= 1.0 && k >= 1.0)?;
            if p == 1.0 {
                0.0
            } else {
                solve(-p, 0.0, 1.0, |x| -t_tails(x, k))
            }
        }
        F::f_dist => {
            let (x, a, b) = (n(0)?, n(1)?.trunc(), n(2)?.trunc());
            need(x >= 0.0 && a >= 1.0 && b >= 1.0)?;
            if yes(3)? {
                beta_part(a / 2.0, b / 2.0, a * x / (a * x + b))
            } else if x == 0.0 {
                need(a > 1.0)?;
                if a == 2.0 { 1.0 } else { 0.0 }
            } else {
                (lgam((a + b) / 2.0) - lgam(a / 2.0) - lgam(b / 2.0)
                    + a / 2.0 * (a / b).ln()
                    + (a / 2.0 - 1.0) * x.ln()
                    - (a + b) / 2.0 * (a * x / b).ln_1p())
                .exp()
            }
        }
        F::f_dist_rt | F::fdist => {
            let (x, a, b) = (n(0)?, n(1)?.trunc(), n(2)?.trunc());
            need(x >= 0.0 && a >= 1.0 && b >= 1.0)?;
            f_above(x, a, b)
        }
        F::f_inv => {
            let (p, a, b) = (n(0)?, n(1)?.trunc(), n(2)?.trunc());
            need((0.0..1.0).contains(&p) && a >= 1.0 && b >= 1.0)?;
            if p == 0.0 {
                0.0
            } else {
                solve(p, 0.0, 1.0, |x| {
                    beta_part(a / 2.0, b / 2.0, a * x / (a * x + b))
                })
            }
        }
        F::f_inv_rt | F::finv => {
            let (p, a, b) = (n(0)?, n(1)?.trunc(), n(2)?.trunc());
            need(p > 0.0 && p <= 1.0 && a >= 1.0 && b >= 1.0)?;
            if p == 1.0 {
                0.0
            } else {
                solve(-p, 0.0, 1.0, |x| -f_above(x, a, b))
            }
        }
        F::confidence | F::confidence_norm | F::confidence_t => {
            let (p, s, k) = (n(0)?, n(1)?, n(2)?.trunc());
            need(p > 0.0 && p < 1.0 && s > 0.0 && k >= 1.0)?;
            if f == F::confidence_t && k == 1.0 {
                return Err(DIV0);
            }
            s / k.sqrt()
                * if f == F::confidence_t {
                    below_t(1.0 - p / 2.0, k - 1.0)
                } else {
                    -bell_at(p / 2.0)
                }
        }

        F::effect => {
            let (r, k) = (n(0)?, n(1)?.trunc());
            need(r > 0.0 && k >= 1.0)?;
            (1.0 + r / k).powf(k) - 1.0
        }
        F::nominal => {
            let (r, k) = (n(0)?, n(1)?.trunc());
            need(r > 0.0 && k >= 1.0)?;
            ((1.0 + r).powf(1.0 / k) - 1.0) * k
        }
        F::rri => {
            let (k, p, q) = (n(0)?, n(1)?, n(2)?);
            need(k > 0.0 && p != 0.0)?;
            (q / p).powf(1.0 / k) - 1.0
        }
        F::pduration => {
            let (r, p, q) = (n(0)?, n(1)?, n(2)?);
            need(r > 0.0 && p > 0.0 && q > 0.0)?;
            (q.ln() - p.ln()) / r.ln_1p()
        }
        F::ispmt => n(3)? * n(0)? * (n(1)? / n(2)? - 1.0),
        F::dollarde | F::dollarfr => {
            let (x, k) = (n(0)?, n(1)?.trunc());
            need(k >= 0.0)?;
            if k == 0.0 {
                return Err(DIV0);
            }
            let w = 10f64.powf(k.log10().ceil());
            x.trunc()
                + if f == F::dollarde {
                    x.fract() * w / k
                } else {
                    x.fract() * k / w
                }
        }
        F::syd => {
            let (c, s, l, p) = (n(0)?, n(1)?, n(2)?, n(3)?);
            need(l > 0.0 && p >= 1.0 && p <= l)?;
            (c - s) * (l - p + 1.0) * 2.0 / (l * (l + 1.0))
        }
        F::db => {
            let (c, s, l, p, m) = (n(0)?, n(1)?, n(2)?, n(3)?.trunc(), or(4, 12.0)?.trunc());
            need(
                c >= 0.0
                    && s >= 0.0
                    && l > 0.0
                    && p >= 1.0
                    && (1.0..=12.0).contains(&m)
                    && p <= l + (m < 12.0) as u8 as f64,
            )?;
            if c == 0.0 {
                return Ok(0.0.into());
            }
            let r = ((1.0 - (s / c).powf(1.0 / l)) * 1000.0).round() / 1000.0;
            let mut d = c * r * m / 12.0;
            let mut sum = d;
            for i in 2..=p as u32 {
                d = (c - sum) * r * if i as f64 > l { (12.0 - m) / 12.0 } else { 1.0 };
                sum += d;
            }
            d
        }
        F::ddb => {
            let (c, s, l, p, k) = (n(0)?, n(1)?, n(2)?, n(3)?, or(4, 2.0)?);
            need(c >= 0.0 && s >= 0.0 && l > 0.0 && p > 0.0 && p <= l && k > 0.0)?;
            ddb(c, s, l, p, k)
        }
        F::vdb => {
            let (c, s, l, from, to, k) = (n(0)?, n(1)?, n(2)?, n(3)?, n(4)?, or(5, 2.0)?);
            need(
                c >= 0.0 && s >= 0.0 && l > 0.0 && from >= 0.0 && from <= to && to <= l && k > 0.0,
            )?;
            vdb(c, s, l, from, to, k, !has(6) || !yes(6)?)
        }
        F::cumipmt | F::cumprinc => {
            let (r, k, p, from, to, ty) = (
                n(0)?,
                n(1)?.trunc(),
                n(2)?,
                n(3)?.trunc(),
                n(4)?.trunc(),
                n(5)?,
            );
            need(
                r > 0.0
                    && k > 0.0
                    && p > 0.0
                    && from >= 1.0
                    && from <= to
                    && to <= k
                    && (ty == 0.0 || ty == 1.0)
                    && to < 1e6,
            )?;
            let g = (1.0 + r).powf(k);
            let pay = -p * g * r / ((g - 1.0) * (1.0 + r * ty));
            let (mut left, mut sum) = (p, 0.0);
            for i in 1..=to as u32 {
                let int = if ty == 1.0 && i == 1 { 0.0 } else { left * r };
                let main = -pay - int;
                left -= main;
                if i as f64 >= from {
                    sum += if f == F::cumipmt { -int } else { -main };
                }
            }
            sum
        }

        F::valuetotext => return Ok(as_text(&a[0], or(1, 0.0)? == 1.0).into()),
        F::bin2hex
        | F::bin2oct
        | F::hex2bin
        | F::hex2oct
        | F::oct2bin
        | F::oct2hex
        | F::oct2dec
        | F::dec2oct => {
            let v = match f {
                F::bin2hex | F::bin2oct => base(&t(0)?, 2, 10)?,
                F::hex2bin | F::hex2oct => base(&t(0)?, 16, 10)?,
                F::dec2oct => {
                    let x = n(0)?.trunc();
                    need(x.abs() < 1e12)?;
                    x as i64
                }
                _ => base(&t(0)?, 8, 10)?,
            };
            let p = places.transpose()?;
            return match f {
                F::oct2dec => Ok(Val::Double(v as f64)),
                F::bin2hex | F::oct2hex => shown(v, 16, 10, p, -(1 << 39), (1 << 39) - 1),
                F::hex2bin | F::oct2bin => shown(v, 2, 10, p, -512, 511),
                _ => shown(v, 8, 10, p, -(1 << 29), (1 << 29) - 1),
            };
        }
        F::convert => convert(n(0)?, &t(1)?, &t(2)?).ok_or(NA)?,
        F::lenb => t(0)?.encode_utf16().count() as f64,
        F::encodeurl => {
            return Ok(t(0)?
                .bytes()
                .map(|b| {
                    if b.is_ascii_alphanumeric() || b"-_.~".contains(&b) {
                        (b as char).to_string()
                    } else {
                        format!("%{b:02X}")
                    }
                })
                .collect::<String>()
                .into());
        }
        F::regextest => {
            return Ok(regex(&t(1)?, or(2, 0.0)?)?
                .find(&t(0)?.chars().collect::<Vec<_>>(), 0)
                .is_some()
                .into());
        }
        F::regexreplace => {
            let (s, new, which, r) = (
                t(0)?.chars().collect::<Vec<_>>(),
                t(2)?.chars().collect::<Vec<_>>(),
                or(3, 0.0)?.trunc(),
                regex(&t(1)?, or(4, 0.0)?)?,
            );
            let all = hits(&r, &s);
            let pick = if which < 0.0 {
                all.len() as f64 + which
            } else {
                which - 1.0
            };
            let (mut o, mut at) = (String::new(), 0);
            for (i, c) in all.iter().enumerate() {
                if which != 0.0 && i as f64 != pick {
                    continue;
                }
                let (from, to) = c[0].unwrap();
                o.extend(&s[at..from]);
                let mut k = 0;
                while k < new.len() {
                    if new[k] == '$'
                        && let Some(d) = new.get(k + 1).and_then(|c| c.to_digit(10))
                    {
                        if let Some(Some((a, b))) = c.get(d as usize) {
                            o.extend(&s[*a..*b]);
                        }
                        k += 2;
                    } else {
                        o.push(new[k]);
                        k += 1;
                    }
                }
                at = to;
            }
            o.extend(&s[at..]);
            return Ok(o.into());
        }
        _ => return Err(UNKNOWN),
    })
}
type Caps = Vec<Option<(usize, usize)>>;
fn regex(p: &str, fold: f64) -> R<crate::regex::Program> {
    crate::regex::Program::new(p, fold == 1.0, false).ok_or(VALUE)
}
fn hits(r: &crate::regex::Program, s: &[char]) -> Vec<Caps> {
    let (mut o, mut at) = (vec![], 0);
    while at <= s.len()
        && let Some(c) = r.find(s, at)
    {
        let Some((from, to)) = c[0] else { break };
        at = if to > from { to } else { to + 1 };
        o.push(c);
    }
    o
}
fn binom(k: f64, m: f64, p: f64) -> f64 {
    if p == 0.0 || p == 1.0 {
        return (k == m * p) as u8 as f64;
    }
    if m < 1000.0 {
        let c = (1..=k.min(m - k) as u32)
            .fold(1.0, |a, i| a * (m - k.min(m - k) + i as f64) / i as f64);
        let v = c * p.powf(k) * (1.0 - p).powf(m - k);
        if v.is_normal() {
            return v;
        }
    }
    (choose_ln(m, k) + k * p.ln() + (m - k) * (-p).ln_1p()).exp()
}
fn binom_below(k: f64, m: f64, p: f64) -> f64 {
    if k >= m || p == 0.0 {
        1.0
    } else {
        beta_part(m - k, k + 1.0, 1.0 - p)
    }
}
fn ddb(c: f64, s: f64, l: f64, p: f64, k: f64) -> f64 {
    let r = (k / l).min(1.0);
    let old = if r == 1.0 {
        if p == 1.0 { c } else { 0.0 }
    } else {
        c * (1.0 - r).powf(p - 1.0)
    };
    let new = c * (1.0 - r).powf(p);
    (if new < s { old - s } else { old - new }).max(0.0)
}
fn vdb(c: f64, s: f64, l: f64, from: f64, to: f64, k: f64, turn: bool) -> f64 {
    let (a, b) = (from.floor(), to.ceil());
    if !turn {
        return (a as u32 + 1..=b as u32)
            .map(|i| {
                let i = i as f64;
                ddb(c, s, l, i, k)
                    * if i == a + 1.0 {
                        to.min(a + 1.0) - from
                    } else if i == b {
                        to + 1.0 - b
                    } else {
                        1.0
                    }
            })
            .sum();
    }
    // Straight lines from where they take off more.
    let part = |c: f64, l: f64, to: f64| {
        let (mut sum, mut left, mut line, mut flat) = (0.0, c - s, 0.0, false);
        for i in 1..=to.ceil() as u32 {
            let i = i as f64;
            let one = if flat {
                line
            } else {
                let d = ddb(c, s, l, i, k);
                line = left / (l - (i - 1.0));
                if line > d {
                    flat = true;
                    line
                } else {
                    left -= d;
                    d
                }
            };
            sum += if i == to.ceil() {
                one * (to + 1.0 - to.ceil())
            } else {
                one
            };
        }
        sum
    };
    part(c, l, to) - part(c, l, from)
}
fn roman(n: f64, form: usize) -> R<Val> {
    if !(0.0..4000.0).contains(&n) || form > 4 {
        return Err(VALUE);
    }
    const S: [char; 7] = ['M', 'D', 'C', 'L', 'X', 'V', 'I'];
    const V: [u32; 7] = [1000, 500, 100, 50, 10, 5, 1];
    let (mut n, mut o) = (n as u32, String::new());
    for i in 0..4 {
        let k = 2 * i;
        let d = n / V[k];
        if d % 5 == 4 {
            // The shorter forms take off from a letter further on.
            let mut at = k;
            let j = if d == 4 { k - 1 } else { k - 2 };
            let mut s = 0;
            while s < form && at + 1 < 7 && V[j] - V[at + 1] <= n {
                at += 1;
                s += 1;
            }
            o.push(S[at]);
            o.push(S[j]);
            n = n + V[at] - V[j];
        } else {
            if d > 4 {
                o.push(S[k - 1]);
            }
            (0..d % 5).for_each(|_| o.push(S[k]));
            n %= V[k];
        }
    }
    Ok(o.into())
}
/// One value as text; `strict`: as it would stand in a formula.
fn as_text(v: &Val, strict: bool) -> String {
    match v {
        Val::Str(s) if strict => format!("\"{}\"", s.replace('"', "\"\"")),
        Val::Err(e) => calc::err_text(*e).into(),
        v => text(v).map_or(String::new(), |s| s.to_string()),
    }
}

/// Units: what they measure, how big they are, and whether k, M and so on go before them.
const UNITS: &[(&str, char, f64, bool)] = &[
    ("g", 'm', 1.0, true),
    ("sg", 'm', 14593.9029372064, false),
    ("lbm", 'm', 453.59237, false),
    ("u", 'm', 1.66053100460465e-24, true),
    ("ozm", 'm', 28.349523125, false),
    ("grain", 'm', 0.06479891, false),
    ("cwt", 'm', 45359.237, false),
    ("shweight", 'm', 45359.237, false),
    ("uk_cwt", 'm', 50802.34544, false),
    ("lcwt", 'm', 50802.34544, false),
    ("hweight", 'm', 50802.34544, false),
    ("stone", 'm', 6350.29318, false),
    ("ton", 'm', 907184.74, false),
    ("uk_ton", 'm', 1016046.9088, false),
    ("LTON", 'm', 1016046.9088, false),
    ("brton", 'm', 1016046.9088, false),
    ("m", 'l', 1.0, true),
    ("mi", 'l', 1609.344, false),
    ("Nmi", 'l', 1852.0, false),
    ("in", 'l', 0.0254, false),
    ("ft", 'l', 0.3048, false),
    ("yd", 'l', 0.9144, false),
    ("ang", 'l', 1e-10, true),
    ("ell", 'l', 1.143, false),
    ("ly", 'l', 9.4607304725808e15, true),
    ("parsec", 'l', 3.08567758128155e16, true),
    ("pc", 'l', 3.08567758128155e16, true),
    ("Picapt", 'l', 0.0254 / 72.0, false),
    ("Pica", 'l', 0.0254 / 72.0, false),
    ("pica", 'l', 0.0254 / 6.0, false),
    ("survey_mi", 'l', 1609.34721869444, false),
    ("yr", 't', 31557600.0, false),
    ("day", 't', 86400.0, false),
    ("d", 't', 86400.0, false),
    ("hr", 't', 3600.0, false),
    ("mn", 't', 60.0, false),
    ("min", 't', 60.0, false),
    ("sec", 't', 1.0, true),
    ("s", 't', 1.0, true),
    ("Pa", 'p', 1.0, true),
    ("p", 'p', 1.0, true),
    ("atm", 'p', 101325.0, true),
    ("at", 'p', 101325.0, true),
    ("mmHg", 'p', 133.322, true),
    ("psi", 'p', 6894.75729316836, false),
    ("Torr", 'p', 101325.0 / 760.0, false),
    ("N", 'f', 1.0, true),
    ("dyn", 'f', 1e-5, true),
    ("dy", 'f', 1e-5, true),
    ("lbf", 'f', 4.4482216152605, false),
    ("pond", 'f', 0.00980665, true),
    ("J", 'e', 1.0, true),
    ("e", 'e', 1e-7, true),
    ("c", 'e', 4.184, true),
    ("cal", 'e', 4.1868, true),
    ("eV", 'e', 1.602176487e-19, true),
    ("ev", 'e', 1.602176487e-19, true),
    ("HPh", 'e', 2684519.53769617, false),
    ("hh", 'e', 2684519.53769617, false),
    ("Wh", 'e', 3600.0, true),
    ("wh", 'e', 3600.0, true),
    ("flb", 'e', 1.3558179483314, false),
    ("BTU", 'e', 1055.05585262, false),
    ("btu", 'e', 1055.05585262, false),
    ("HP", 'w', 745.69987158227, false),
    ("h", 'w', 745.69987158227, false),
    ("PS", 'w', 735.49875, false),
    ("W", 'w', 1.0, true),
    ("w", 'w', 1.0, true),
    ("T", 'g', 1.0, true),
    ("ga", 'g', 1e-4, true),
    ("C", 'c', 1.0, false),
    ("cel", 'c', 1.0, false),
    ("F", 'c', 2.0, false),
    ("fah", 'c', 2.0, false),
    ("K", 'c', 3.0, false),
    ("kel", 'c', 3.0, false),
    ("Rank", 'c', 4.0, false),
    ("Reau", 'c', 5.0, false),
    ("tsp", 'v', 4.92892159375e-6, false),
    ("tspm", 'v', 5e-6, false),
    ("tbs", 'v', 1.478676478125e-5, false),
    ("oz", 'v', 2.95735295625e-5, false),
    ("cup", 'v', 2.365882365e-4, false),
    ("pt", 'v', 4.73176473e-4, false),
    ("us_pt", 'v', 4.73176473e-4, false),
    ("uk_pt", 'v', 5.6826125e-4, false),
    ("qt", 'v', 9.46352946e-4, false),
    ("uk_qt", 'v', 1.1365225e-3, false),
    ("gal", 'v', 3.785411784e-3, false),
    ("uk_gal", 'v', 4.54609e-3, false),
    ("l", 'v', 1e-3, true),
    ("L", 'v', 1e-3, true),
    ("lt", 'v', 1e-3, true),
    ("ang3", 'v', 1e-30, true),
    ("barrel", 'v', 0.158987294928, false),
    ("bushel", 'v', 0.03523907016688, false),
    ("ft3", 'v', 0.028316846592, false),
    ("in3", 'v', 1.6387064e-5, false),
    ("m3", 'v', 1.0, true),
    ("mi3", 'v', 4168181825.44058, false),
    ("yd3", 'v', 0.764554857984, false),
    ("GRT", 'v', 2.8316846592, false),
    ("regton", 'v', 2.8316846592, false),
    ("MTON", 'v', 1.13267386368, false),
    ("uk_acre", 'a', 4046.8564224, false),
    ("us_acre", 'a', 4046.87260987425, false),
    ("ar", 'a', 100.0, true),
    ("ha", 'a', 10000.0, false),
    ("ft2", 'a', 0.09290304, false),
    ("in2", 'a', 0.00064516, false),
    ("m2", 'a', 1.0, true),
    ("mi2", 'a', 2589988.110336, false),
    ("Nmi2", 'a', 3429904.0, false),
    ("yd2", 'a', 0.83612736, false),
    ("Morgen", 'a', 2500.0, false),
    ("bit", 'b', 1.0, true),
    ("byte", 'b', 8.0, true),
    ("m/s", 's', 1.0, true),
    ("m/sec", 's', 1.0, true),
    ("m/h", 's', 1.0 / 3600.0, true),
    ("m/hr", 's', 1.0 / 3600.0, true),
    ("mph", 's', 0.44704, false),
    ("kn", 's', 1852.0 / 3600.0, false),
    ("admkn", 's', 0.514773333333333, false),
];
fn unit(s: &str) -> Option<(char, f64)> {
    let s = s.replace('^', "");
    let find = |s: &str| UNITS.iter().find(|u| u.0 == s);
    if let Some(u) = find(&s) {
        return Some((u.1, u.2));
    }
    const BIG: &[(&str, f64)] = &[
        ("da", 1e1),
        ("Y", 1e24),
        ("Z", 1e21),
        ("E", 1e18),
        ("P", 1e15),
        ("T", 1e12),
        ("G", 1e9),
        ("M", 1e6),
        ("k", 1e3),
        ("h", 1e2),
        ("e", 1e1),
        ("d", 1e-1),
        ("c", 1e-2),
        ("m", 1e-3),
        ("u", 1e-6),
        ("n", 1e-9),
        ("p", 1e-12),
        ("f", 1e-15),
        ("a", 1e-18),
        ("z", 1e-21),
        ("y", 1e-24),
    ];
    const BYTES: &[(&str, f64)] = &[
        ("Yi", 80.0),
        ("Zi", 70.0),
        ("Ei", 60.0),
        ("Pi", 50.0),
        ("Ti", 40.0),
        ("Gi", 30.0),
        ("Mi", 20.0),
        ("ki", 10.0),
    ];
    if let Some((u, k)) = BYTES
        .iter()
        .find_map(|(p, k)| Some((find(s.strip_prefix(p)?)?, *k)))
        .filter(|u| u.0.1 == 'b')
    {
        return Some((u.1, u.2 * 2f64.powf(k)));
    }
    let (u, k) = BIG
        .iter()
        .find_map(|(p, k)| Some((find(s.strip_prefix(p)?).filter(|u| u.3)?, *k)))?;
    let power = if u.0.ends_with('2') {
        2
    } else if u.0.ends_with('3') {
        3
    } else {
        1
    };
    Some((u.1, u.2 * k.powi(power)))
}
fn convert(x: f64, from: &str, to: &str) -> Option<f64> {
    let ((k, a), (k2, b)) = (unit(from)?, unit(to)?);
    if k != k2 {
        return None;
    }
    if k != 'c' {
        return Some(if from == to { x } else { x * a / b });
    }
    let kelvin = match a as u8 {
        1 => x + 273.15,
        2 => (x + 459.67) / 1.8,
        3 => x,
        4 => x / 1.8,
        _ => x * 1.25 + 273.15,
    };
    Some(match (a as u8, b as u8) {
        (1, 2) => x * 1.8 + 32.0,
        (2, 1) => (x - 32.0) / 1.8,
        (a, b) if a == b => x,
        (_, 1) => kelvin - 273.15,
        (_, 2) => kelvin * 1.8 - 459.67,
        (_, 3) => kelvin,
        (_, 4) => kelvin * 1.8,
        _ => (kelvin - 273.15) * 0.8,
    })
}

// ---- Blocks ----

/// A block with its values of now.
pub fn grab(vm: &mut Vm, at: &At, x: &X) -> R<Grid> {
    if let X::R(s, a) = x {
        calc::fresh(vm, *s, a, at.deep)?;
    }
    let (mut r, mut c) = calc::dims(x);
    // The empty end of whole columns and rows does not count.
    if r * c > 100_000 {
        let l = calc::live(&vm.w, x);
        (r, c) = (l.0, l.1);
    }
    if r * c > 5_000_000 {
        return Err(NUM);
    }
    let v = (0..r)
        .flat_map(|i| (0..c).map(move |j| (i, j)))
        .map(|(i, j)| calc::pick(&vm.w, x, i, j).clone())
        .collect();
    Ok(Grid {
        rows: r,
        cols: c,
        v,
    })
}
impl Grid {
    fn at(&self, r: usize, c: usize) -> &Val {
        &self.v[r * self.cols + c]
    }
    fn turned(&self) -> Grid {
        Grid {
            rows: self.cols,
            cols: self.rows,
            v: (0..self.cols)
                .flat_map(|c| (0..self.rows).map(move |r| (r, c)))
                .map(|(r, c)| self.at(r, c).clone())
                .collect(),
        }
    }
    fn lines(&self) -> Vec<Vec<Val>> {
        self.v
            .chunks(self.cols.max(1))
            .map(<[Val]>::to_vec)
            .collect()
    }
    fn numbers(&self) -> R<Vec<f64>> {
        self.v
            .iter()
            .map(|v| {
                if let Val::Err(e) = v {
                    Err(*e)
                } else {
                    plain(v).ok_or(VALUE)
                }
            })
            .collect()
    }
}
fn block(lines: Vec<Vec<Val>>, turn: bool) -> R<X> {
    let cols = lines.first().map_or(0, Vec::len);
    if cols == 0 {
        return Err(CALC);
    }
    let g = Grid {
        rows: lines.len(),
        cols,
        v: lines.into_iter().flatten().collect(),
    };
    Ok(X::A(Rc::new(if turn { g.turned() } else { g })))
}
/// Pairs of numbers out of two blocks of one size.
fn pairs(vm: &mut Vm, at: &At, l: &[X], i: usize) -> R<Vec<(f64, f64)>> {
    let (a, b) = (
        grab(vm, at, l.get(i).ok_or(VALUE)?)?,
        grab(vm, at, l.get(i + 1).ok_or(VALUE)?)?,
    );
    if a.v.len() != b.v.len() {
        return Err(NA);
    }
    let mut o = vec![];
    for (x, y) in a.v.iter().zip(&b.v) {
        if let Val::Err(e) = x {
            return Err(*e);
        }
        if let Val::Err(e) = y {
            return Err(*e);
        }
        o.extend(plain(x).zip(plain(y)));
    }
    Ok(o)
}
/// Numbers as AVERAGEA and its like take them: text is 0 and TRUE is 1.
fn all_numbers(vm: &mut Vm, at: &At, l: &[X]) -> R<Vec<f64>> {
    let mut o = vec![];
    for x in l {
        if let X::V(v) = x {
            o.push(calc::num(v)?);
            continue;
        }
        for v in grab(vm, at, x)?.v {
            match v {
                Val::Err(e) => return Err(e),
                Val::Empty | Val::Missing => {}
                Val::Str(_) => o.push(0.0),
                Val::Bool(b) => o.push(b as u8 as f64),
                v => o.extend(plain(&v)),
            }
        }
    }
    Ok(o)
}
fn mean(v: &[f64]) -> f64 {
    v.iter().sum::<f64>() / v.len() as f64
}
/// The sum of the squares of what each is off the mean.
fn off(v: &[f64]) -> f64 {
    let m = mean(v);
    v.iter().map(|x| (x - m) * (x - m)).sum()
}

/// Solves a system of equations; also gives the determinant.
fn eliminate(mut m: Vec<Vec<f64>>, n: usize) -> (Vec<Vec<f64>>, f64) {
    let mut det = 1.0;
    for i in 0..n {
        let p = (i..n)
            .max_by(|a, b| m[*a][i].abs().total_cmp(&m[*b][i].abs()))
            .unwrap();
        if m[p][i].abs() < 1e-300 {
            return (m, 0.0);
        }
        if p != i {
            m.swap(p, i);
            det = -det;
        }
        det *= m[i][i];
        let top = m[i].clone();
        for (k, row) in m.iter_mut().enumerate() {
            if k > i {
                let q = row[i] / top[i];
                row.iter_mut().zip(&top).for_each(|(a, b)| *a -= q * b);
            }
        }
    }
    for i in (0..n).rev() {
        let q = m[i][i];
        m[i].iter_mut().for_each(|x| *x /= q);
        let low = m[i].clone();
        for row in m.iter_mut().take(i) {
            let q = row[i];
            row.iter_mut().zip(&low).for_each(|(a, b)| *a -= q * b);
        }
    }
    (m, det)
}
struct Fit {
    /// For each x, and last the constant.
    b: Vec<f64>,
    se: Vec<f64>,
    r2: f64,
    sey: f64,
    f: f64,
    df: f64,
    reg: f64,
    res: f64,
}
/// The line through points by least squares: `x` holds a row for each point.
fn fit(y: &[f64], x: &[Vec<f64>], constant: bool) -> R<Fit> {
    let (n, k) = (y.len(), x[0].len());
    let mx: Vec<f64> = (0..k)
        .map(|j| {
            if constant {
                x.iter().map(|r| r[j]).sum::<f64>() / n as f64
            } else {
                0.0
            }
        })
        .collect();
    let my = if constant { mean(y) } else { 0.0 };
    let m: Vec<Vec<f64>> = (0..k)
        .map(|i| {
            let mut row: Vec<f64> = (0..k)
                .map(|j| x.iter().map(|r| (r[i] - mx[i]) * (r[j] - mx[j])).sum())
                .collect();
            row.push(
                x.iter()
                    .zip(y)
                    .map(|(r, y)| (r[i] - mx[i]) * (y - my))
                    .sum(),
            );
            row.extend((0..k).map(|j| (i == j) as u8 as f64));
            row
        })
        .collect();
    let (m, det) = eliminate(m, k);
    if det == 0.0 {
        return Err(NUM);
    }
    let mut b: Vec<f64> = m.iter().map(|r| r[k]).collect();
    let c = my - b.iter().zip(&mx).map(|(b, x)| b * x).sum::<f64>();
    let res: f64 = x
        .iter()
        .zip(y)
        .map(|(r, y)| (y - c - r.iter().zip(&b).map(|(x, b)| x * b).sum::<f64>()).powi(2))
        .sum();
    let all: f64 = y.iter().map(|y| (y - my) * (y - my)).sum();
    let df = n as f64 - k as f64 - constant as u8 as f64;
    let s2 = if df > 0.0 { res / df } else { 0.0 };
    let mut se: Vec<f64> = (0..k).map(|i| (s2 * m[i][k + 1 + i]).sqrt()).collect();
    let mid: f64 = (0..k)
        .flat_map(|i| (0..k).map(move |j| (i, j)))
        .map(|(i, j)| mx[i] * mx[j] * m[i][k + 1 + j])
        .sum();
    se.push(if constant {
        (s2 * (1.0 / n as f64 + mid)).sqrt()
    } else {
        f64::NAN
    });
    b.push(if constant { c } else { 0.0 });
    Ok(Fit {
        b,
        se,
        r2: 1.0 - res / all,
        sey: s2.sqrt(),
        f: (all - res) / k as f64 / s2,
        df,
        reg: all - res,
        res,
    })
}
/// The points for LINEST and its like: values, then a row of x for each of them, and whether they stand below each other.
fn points(vm: &mut Vm, at: &At, l: &[X]) -> R<(Vec<f64>, Vec<Vec<f64>>, bool)> {
    let y = grab(vm, at, l.first().ok_or(VALUE)?)?;
    let down = y.cols == 1;
    let ys = y.numbers()?;
    let xs = match l.get(1) {
        None | Some(X::V(Val::Missing)) => (0..ys.len()).map(|i| vec![i as f64 + 1.0]).collect(),
        Some(x) => rows_of(&grab(vm, at, x)?, ys.len(), down, y.rows == 1 || down)?,
    };
    if xs.len() != ys.len() {
        return Err(REF);
    }
    Ok((ys, xs, down))
}
fn rows_of(g: &Grid, n: usize, down: bool, line: bool) -> R<Vec<Vec<f64>>> {
    let v = g.numbers()?;
    if !line || v.len() == n && (g.rows == 1 || g.cols == 1) {
        return Ok(v.into_iter().map(|x| vec![x]).collect());
    }
    let g = Grid {
        rows: g.rows,
        cols: g.cols,
        v: v.into_iter().map(Val::Double).collect(),
    };
    let g = if down { g } else { g.turned() };
    Ok(g.lines()
        .into_iter()
        .map(|r| r.iter().filter_map(plain).collect())
        .collect())
}

/// The days off of a week from the argument of NETWORKDAYS.INTL.
fn week(v: Option<&Val>) -> R<[bool; 7]> {
    Ok(match v {
        None | Some(Val::Missing | Val::Empty) => MONTHS_OFF[0],
        Some(Val::Str(s)) => {
            if s.len() != 7 || !s.bytes().all(|b| matches!(b, b'0' | b'1')) {
                return Err(VALUE);
            }
            std::array::from_fn(|i| s.as_bytes()[i] == b'1')
        }
        Some(v) => match calc::num(v)? as i32 {
            k @ 1..=7 => MONTHS_OFF[k as usize - 1],
            k @ 11..=17 => std::array::from_fn(|i| i == (k as usize - 11 + 6) % 7),
            _ => return Err(NUM),
        },
    })
}

/// Functions that look at blocks.
pub fn apply(vm: &mut Vm, at: &At, f: F, l: Vec<X>) -> R<X> {
    let has = |i: usize| l.get(i).is_some_and(|x| !matches!(x, X::V(Val::Missing)));
    let need = |i: usize| l.get(i).ok_or(VALUE);
    macro_rules! val {
        ($i:expr) => {
            single(vm, at, need($i)?)?
        };
    }
    macro_rules! num_or {
        ($i:expr, $d:expr) => {
            if has($i) { calc::num(&val!($i))? } else { $d }
        };
    }
    macro_rules! yes_or {
        ($i:expr, $d:expr) => {
            if has($i) { truth(&val!($i))? } else { $d }
        };
    }
    macro_rules! grab {
        ($i:expr) => {
            grab(vm, at, need($i)?)?
        };
    }
    let done = |v: f64| Ok(X::V(calc::fine(v)?));
    match f {
        F::averagea | F::mina | F::maxa | F::stdeva | F::stdevpa | F::vara | F::varpa => {
            let v = all_numbers(vm, at, &l)?;
            let n = v.len() as f64;
            if matches!(f, F::mina | F::maxa) {
                return done(
                    v.iter()
                        .copied()
                        .reduce(|a, b| if f == F::mina { a.min(b) } else { a.max(b) })
                        .unwrap_or(0.0),
                );
            }
            let low = if matches!(f, F::stdeva | F::vara) {
                1.0
            } else {
                0.0
            };
            if n <= low {
                return Err(DIV0);
            }
            done(match f {
                F::averagea => mean(&v),
                F::vara | F::varpa => off(&v) / (n - low),
                _ => (off(&v) / (n - low)).sqrt(),
            })
        }
        F::avedev | F::devsq | F::harmean | F::skew | F::skew_p | F::kurt => {
            let v = calc::numbers(vm, at, &l)?;
            let n = v.len() as f64;
            if v.is_empty() {
                return Err(if matches!(f, F::skew | F::skew_p | F::kurt) {
                    DIV0
                } else {
                    if f == F::harmean { NA } else { NUM }
                });
            }
            let m = mean(&v);
            let power = |s: f64, p: i32| v.iter().map(|x| ((x - m) / s).powi(p)).sum::<f64>();
            match f {
                F::avedev => done(v.iter().map(|x| (x - m).abs()).sum::<f64>() / n),
                F::devsq => done(off(&v)),
                F::harmean => {
                    if v.iter().any(|x| *x <= 0.0) {
                        Err(NUM)
                    } else {
                        done(n / v.iter().map(|x| 1.0 / x).sum::<f64>())
                    }
                }
                _ => {
                    let s = (off(&v) / (n - if f == F::skew_p { 0.0 } else { 1.0 })).sqrt();
                    if n < if f == F::kurt { 4.0 } else { 3.0 } || s == 0.0 {
                        return Err(DIV0);
                    }
                    done(match f {
                        F::skew => n / ((n - 1.0) * (n - 2.0)) * power(s, 3),
                        F::skew_p => power(s, 3) / n,
                        _ => {
                            n * (n + 1.0) / ((n - 1.0) * (n - 2.0) * (n - 3.0)) * power(s, 4)
                                - 3.0 * (n - 1.0).powi(2) / ((n - 2.0) * (n - 3.0))
                        }
                    })
                }
            }
        }
        F::trimmean => {
            let mut v = calc::numbers(vm, at, &l[..1])?;
            let p = calc::num(&val!(1))?;
            if !(0.0..1.0).contains(&p) || v.is_empty() {
                return Err(NUM);
            }
            v.sort_by(f64::total_cmp);
            let k = (v.len() as f64 * p / 2.0) as usize;
            done(mean(&v[k..v.len() - k]))
        }
        F::percentile_exc | F::quartile_exc => {
            let mut v = calc::numbers(vm, at, &l[..1])?;
            v.sort_by(f64::total_cmp);
            let k = calc::num(&val!(1))?;
            let k = if f == F::quartile_exc {
                k.trunc() / 4.0
            } else {
                k
            };
            let p = k * (v.len() + 1) as f64;
            if !(k > 0.0 && k < 1.0) || p < 1.0 || p > v.len() as f64 {
                return Err(NUM);
            }
            let i = p as usize - 1;
            done(v[i] + p.fract() * (v.get(i + 1).unwrap_or(&v[i]) - v[i]))
        }
        F::percentrank | F::percentrank_inc | F::percentrank_exc => {
            let mut v = calc::numbers(vm, at, &l[..1])?;
            v.sort_by(f64::total_cmp);
            let (x, digits) = (calc::num(&val!(1))?, num_or!(2, 3.0).trunc());
            if v.is_empty() || digits < 1.0 {
                return Err(NUM);
            }
            if x < v[0] || x > v[v.len() - 1] {
                return Err(NA);
            }
            let low = v.iter().filter(|y| **y < x).count();
            let place = if v[low] == x {
                low as f64
            } else {
                low as f64 - 1.0 + (x - v[low - 1]) / (v[low] - v[low - 1])
            };
            let n = v.len() as f64;
            let p = if f == F::percentrank_exc {
                (place + 1.0) / (n + 1.0)
            } else if n == 1.0 {
                1.0
            } else {
                place / (n - 1.0)
            };
            let k = 10f64.powf(digits);
            done((p * k + 1e-9).floor() / k)
        }
        F::rank_avg => {
            let (x, v, up) = (
                calc::num(&val!(0))?,
                calc::numbers(vm, at, &l[1..2])?,
                num_or!(2, 0.0) != 0.0,
            );
            let same = v.iter().filter(|y| **y == x).count() as f64;
            if same == 0.0 {
                return Err(NA);
            }
            done(
                v.iter()
                    .filter(|y| if up { **y < x } else { **y > x })
                    .count() as f64
                    + (same + 1.0) / 2.0,
            )
        }
        F::covar | F::covariance_p | F::covariance_s | F::pearson | F::steyx => {
            let p = pairs(vm, at, &l, 0)?;
            let n = p.len() as f64;
            let (x, y): (Vec<f64>, Vec<f64>) = p.iter().copied().unzip();
            if p.is_empty() || f == F::covariance_s && n < 2.0 || f == F::steyx && n < 3.0 {
                return Err(DIV0);
            }
            let (mx, my) = (mean(&x), mean(&y));
            let xy: f64 = p.iter().map(|p| (p.0 - mx) * (p.1 - my)).sum();
            match f {
                F::covariance_s => done(xy / (n - 1.0)),
                F::pearson => {
                    if off(&x) * off(&y) == 0.0 {
                        Err(DIV0)
                    } else {
                        done(xy / (off(&x) * off(&y)).sqrt())
                    }
                }
                F::steyx => {
                    if off(&y) == 0.0 {
                        Err(DIV0)
                    } else {
                        done(((off(&x) - xy * xy / off(&y)) / (n - 2.0)).sqrt())
                    }
                }
                _ => done(xy / n),
            }
        }
        F::sumx2my2 | F::sumx2py2 | F::sumxmy2 => done(
            pairs(vm, at, &l, 0)?
                .iter()
                .map(|(x, y)| match f {
                    F::sumx2my2 => x * x - y * y,
                    F::sumx2py2 => x * x + y * y,
                    _ => (x - y) * (x - y),
                })
                .sum(),
        ),
        F::frequency => {
            let (v, bins) = (calc::numbers(vm, at, &l[..1])?, grab!(1));
            let bins: Vec<f64> = bins.v.iter().filter_map(plain).collect();
            let mut o = vec![0usize; bins.len() + 1];
            for x in v {
                // The smallest limit that it is not above; the first of equals.
                let i = (0..bins.len())
                    .filter(|i| x <= bins[*i])
                    .min_by(|a, b| bins[*a].total_cmp(&bins[*b]))
                    .unwrap_or(bins.len());
                o[i] += 1;
            }
            block(o.into_iter().map(|n| vec![n.into()]).collect(), false)
        }
        F::mode_mult => {
            let v = calc::numbers(vm, at, &l)?;
            let count = |x: f64| v.iter().filter(|y| **y == x).count();
            let most = v.iter().map(|x| count(*x)).max().unwrap_or(0);
            if most < 2 {
                return Err(NA);
            }
            block(
                v.iter()
                    .enumerate()
                    .filter(|(i, x)| count(**x) == most && !v[..*i].contains(x))
                    .map(|x| vec![Val::Double(*x.1)])
                    .collect(),
                false,
            )
        }
        F::multinomial => {
            let v: Vec<f64> = calc::numbers(vm, at, &l)?
                .iter()
                .map(|x| x.trunc())
                .collect();
            if v.iter().any(|x| *x < 0.0 || *x > 1e6) {
                return Err(NUM);
            }
            let (mut all, mut o) = (0.0, 1.0);
            for x in v {
                for i in 1..=x as u32 {
                    all += 1.0;
                    o *= all / i as f64;
                }
            }
            done(o.round())
        }
        F::seriessum => {
            let (x, n, m) = (
                calc::num(&val!(0))?,
                calc::num(&val!(1))?,
                calc::num(&val!(2))?,
            );
            done(
                grab!(3)
                    .numbers()?
                    .iter()
                    .enumerate()
                    .map(|(i, a)| a * x.powf(n + i as f64 * m))
                    .sum(),
            )
        }
        F::mdeterm | F::minverse => {
            let g = grab!(0);
            let n = g.rows;
            if n != g.cols || n > 500 {
                return Err(VALUE);
            }
            let v = g.numbers()?;
            let m: Vec<Vec<f64>> = v
                .chunks(n)
                .enumerate()
                .map(|(i, r)| {
                    r.iter()
                        .copied()
                        .chain((0..n).map(|j| (i == j) as u8 as f64))
                        .collect()
                })
                .collect();
            let (m, det) = eliminate(m, n);
            if f == F::mdeterm {
                return done(det);
            }
            if det.abs() < 1e-14 {
                return Err(NUM);
            }
            block(
                m.into_iter()
                    .map(|r| r[n..].iter().map(|x| Val::Double(*x)).collect())
                    .collect(),
                false,
            )
        }
        F::munit => {
            let n = calc::num(&val!(0))?.trunc();
            if !(1.0..2000.0).contains(&n) {
                return Err(VALUE);
            }
            block(
                (0..n as usize)
                    .map(|i| {
                        (0..n as usize)
                            .map(|j| Val::Double((i == j) as u8 as f64))
                            .collect()
                    })
                    .collect(),
                false,
            )
        }
        F::linest | F::logest | F::trend | F::growth => {
            let (y, x, down) = points(vm, at, &l)?;
            let grow = matches!(f, F::logest | F::growth);
            if grow && y.iter().any(|y| *y <= 0.0) {
                return Err(NUM);
            }
            let y: Vec<f64> = if grow {
                y.iter().map(|y| y.ln()).collect()
            } else {
                y
            };
            if matches!(f, F::linest | F::logest) {
                let r = fit(&y, &x, yes_or!(2, true))?;
                let out = |v: f64| if grow { v.exp() } else { v };
                let k = r.b.len();
                let mut o = vec![
                    (0..k)
                        .map(|i| Val::Double(out(r.b[if i == k - 1 { i } else { k - 2 - i }])))
                        .collect::<Vec<_>>(),
                ];
                if yes_or!(3, false) {
                    let na = || Val::Err(NA);
                    o.push(
                        (0..k)
                            .map(|i| {
                                let v = r.se[if i == k - 1 { i } else { k - 2 - i }];
                                if v.is_nan() { na() } else { v.into() }
                            })
                            .collect(),
                    );
                    for (a, b) in [(r.r2, r.sey), (r.f, r.df), (r.reg, r.res)] {
                        o.push(
                            (0..k)
                                .map(|i| match i {
                                    0 => calc::fine(a).unwrap_or(Val::Err(NUM)),
                                    1 => b.into(),
                                    _ => na(),
                                })
                                .collect(),
                        );
                    }
                }
                return block(o, false);
            }
            let r = fit(&y, &x, yes_or!(3, true))?;
            let (new, shape) = if has(2) {
                let g = grab!(2);
                let one = x[0].len() == 1;
                let shape = if one {
                    (g.rows, g.cols)
                } else if down {
                    (g.rows, 1)
                } else {
                    (1, g.cols)
                };
                (
                    if one {
                        g.numbers()?.into_iter().map(|x| vec![x]).collect()
                    } else {
                        rows_of(&g, usize::MAX, down, true)?
                    },
                    shape,
                )
            } else if has(1) || down {
                let n = x.len();
                (x, if down { (n, 1) } else { (1, n) })
            } else {
                let n = x.len();
                (x, (1, n))
            };
            let v: Vec<Val> = new
                .iter()
                .map(|x| {
                    let y =
                        r.b[r.b.len() - 1] + x.iter().zip(&r.b).map(|(x, b)| x * b).sum::<f64>();
                    Val::Double(if grow { y.exp() } else { y })
                })
                .collect();
            Ok(X::A(Rc::new(Grid {
                rows: shape.0,
                cols: shape.1,
                v,
            })))
        }
        F::prob => {
            let p = pairs(vm, at, &l, 0)?;
            let lo = calc::num(&val!(2))?;
            let hi = num_or!(3, lo);
            if p.iter().any(|p| !(0.0..=1.0).contains(&p.1))
                || (p.iter().map(|p| p.1).sum::<f64>() - 1.0).abs() > 1e-9
            {
                return Err(NUM);
            }
            done(
                p.iter()
                    .filter(|p| (lo..=hi).contains(&p.0))
                    .map(|p| p.1)
                    .sum(),
            )
        }
        F::t_test | F::ttest => {
            let (tails, kind) = (calc::num(&val!(2))?.trunc(), calc::num(&val!(3))?.trunc());
            if !matches!(tails as i32, 1 | 2) || !matches!(kind as i32, 1..=3) {
                return Err(NUM);
            }
            let (t, df) = if kind == 1.0 {
                let d: Vec<f64> = pairs(vm, at, &l, 0)?.iter().map(|p| p.0 - p.1).collect();
                let n = d.len() as f64;
                (mean(&d) / (off(&d) / (n - 1.0) / n).sqrt(), n - 1.0)
            } else {
                let (a, b) = (
                    calc::numbers(vm, at, &l[..1])?,
                    calc::numbers(vm, at, &l[1..2])?,
                );
                let (n, m) = (a.len() as f64, b.len() as f64);
                let (u, v) = (off(&a) / (n - 1.0), off(&b) / (m - 1.0));
                if kind == 2.0 {
                    let s = (off(&a) + off(&b)) / (n + m - 2.0);
                    (
                        (mean(&a) - mean(&b)) / (s * (1.0 / n + 1.0 / m)).sqrt(),
                        n + m - 2.0,
                    )
                } else {
                    let (p, q) = (u / n, v / m);
                    (
                        (mean(&a) - mean(&b)) / (p + q).sqrt(),
                        (p + q).powi(2) / (p * p / (n - 1.0) + q * q / (m - 1.0)),
                    )
                }
            };
            if t.is_nan() || df < 1.0 {
                return Err(DIV0);
            }
            done(t_tails(t, df) * tails / 2.0)
        }
        F::f_test | F::ftest => {
            let (a, b) = (
                calc::numbers(vm, at, &l[..1])?,
                calc::numbers(vm, at, need(1).map(std::slice::from_ref)?)?,
            );
            if a.len() < 2 || b.len() < 2 || off(&a) == 0.0 || off(&b) == 0.0 {
                return Err(DIV0);
            }
            let (n, m) = (a.len() as f64 - 1.0, b.len() as f64 - 1.0);
            let p = f_above(off(&a) / n / (off(&b) / m), n, m);
            done(2.0 * p.min(1.0 - p))
        }
        F::chisq_test | F::chitest => {
            let (a, b) = (grab!(0), grab!(1));
            if (a.rows, a.cols) != (b.rows, b.cols) || a.v.len() < 2 {
                return Err(NA);
            }
            let x: f64 = a
                .numbers()?
                .iter()
                .zip(b.numbers()?)
                .map(|(a, b)| (a - b) * (a - b) / b)
                .sum();
            let df = if a.rows == 1 || a.cols == 1 {
                a.v.len() - 1
            } else {
                (a.rows - 1) * (a.cols - 1)
            };
            done(gamma_parts(df as f64 / 2.0, x / 2.0).1)
        }
        F::z_test | F::ztest => {
            let v = calc::numbers(vm, at, &l[..1])?;
            if v.is_empty() {
                return Err(NA);
            }
            let (m, n) = (calc::num(&val!(1))?, v.len() as f64);
            let s = num_or!(2, (off(&v) / (n - 1.0)).sqrt());
            if s <= 0.0 {
                return Err(if has(2) { NUM } else { DIV0 });
            }
            done(1.0 - calc::bell((mean(&v) - m) / (s / n.sqrt())))
        }

        F::xnpv | F::xirr => {
            let k = (f == F::xnpv) as usize;
            let p = {
                let (v, d) = (grab!(k).numbers()?, grab!(k + 1).numbers()?);
                if v.len() != d.len() || v.is_empty() {
                    return Err(NUM);
                }
                v.into_iter()
                    .zip(d.into_iter().map(f64::floor))
                    .collect::<Vec<_>>()
            };
            let first = p[0].1;
            if p.iter().any(|p| p.1 < first) {
                return Err(NUM);
            }
            let worth = |r: f64| {
                p.iter()
                    .map(|p| p.0 / (1.0 + r).powf((p.1 - first) / 365.0))
                    .sum::<f64>()
            };
            if k == 1 {
                let r = calc::num(&val!(0))?;
                return if r <= 0.0 { Err(NUM) } else { done(worth(r)) };
            }
            if !(p.iter().any(|p| p.0 > 0.0) && p.iter().any(|p| p.0 < 0.0)) {
                return Err(NUM);
            }
            done(rate(num_or!(2, 0.1), worth)?)
        }
        F::mirr => {
            let (v, r, q) = (
                calc::numbers(vm, at, &l[..1])?,
                calc::num(&val!(1))?,
                calc::num(&val!(2))?,
            );
            let n = v.len() as f64;
            let now = |r: f64, s: f64| {
                v.iter()
                    .enumerate()
                    .filter(|x| x.1 * s > 0.0)
                    .map(|(i, x)| x / (1.0 + r).powi(i as i32 + 1))
                    .sum::<f64>()
            };
            let (plus, minus) = (now(q, 1.0), now(r, -1.0));
            if plus == 0.0 || minus == 0.0 {
                return Err(DIV0);
            }
            done((-plus * (1.0 + q).powf(n) / (minus * (1.0 + r))).powf(1.0 / (n - 1.0)) - 1.0)
        }
        F::fvschedule => {
            let p = calc::num(&val!(0))?;
            done(
                grab!(1)
                    .v
                    .iter()
                    .try_fold(p, |a, v| calc::num(v).map(|v| a * (1.0 + v)))?,
            )
        }
        F::networkdays_intl | F::workday_intl => {
            let (a, b) = (calc::num(&val!(0))?.floor(), calc::num(&val!(1))?.trunc());
            let free = week(if has(2) { Some(val!(2)) } else { None }.as_ref())?;
            let off = if has(3) {
                calc::numbers(vm, at, &l[3..4])?
            } else {
                vec![]
            };
            let work = |d: f64| !free[((weekday(d) + 5) % 7) as usize] && !off.contains(&d);
            if f == F::workday_intl {
                if free.iter().all(|x| *x) {
                    return Err(VALUE);
                }
                if b.abs() > 1e6 {
                    return Err(NUM);
                }
                let (mut d, mut left) = (a, b.abs());
                while left > 0.0 {
                    d += b.signum();
                    left -= work(d) as u8 as f64;
                }
                return if d < 0.0 { Err(NUM) } else { done(d) };
            }
            if (a - b).abs() > 3e6 {
                return Err(NUM);
            }
            let n = (a.min(b) as i64..=a.max(b) as i64)
                .filter(|d| work(*d as f64))
                .count() as f64;
            done(if a > b { -n } else { n })
        }
        F::dsum
        | F::daverage
        | F::dcount
        | F::dcounta
        | F::dget
        | F::dmax
        | F::dmin
        | F::dproduct
        | F::dstdev
        | F::dstdevp
        | F::dvar
        | F::dvarp => {
            let (data, ask) = (grab!(0), grab!(2));
            let head = |v: &Val| text(v).map(|s| s.trim().to_lowercase()).unwrap_or_default();
            let col = if !has(1) {
                None
            } else {
                let k = match val!(1) {
                    Val::Str(s) => (0..data.cols)
                        .find(|c| head(data.at(0, *c)) == s.trim().to_lowercase())
                        .ok_or(VALUE)?,
                    v => (calc::num(&v)? as usize)
                        .checked_sub(1)
                        .filter(|k| *k < data.cols)
                        .ok_or(VALUE)?,
                };
                Some(k)
            };
            if col.is_none() && !matches!(f, F::dcount | F::dcounta) {
                return Err(VALUE);
            }
            let mut out = vec![];
            for r in 1..data.rows {
                // A row fits if it fits all of one row of the conditions.
                let ok = (1..ask.rows).any(|q| {
                    (0..ask.cols).all(|c| {
                        let want = ask.at(q, c);
                        if matches!(want, Val::Empty) || matches!(ask.at(0, c), Val::Empty) {
                            return true;
                        }
                        let Some(k) =
                            (0..data.cols).find(|k| head(data.at(0, *k)) == head(ask.at(0, c)))
                        else {
                            return true;
                        };
                        // Plain text is what the cell starts with.
                        let want = match want {
                            Val::Str(s) if !s.starts_with(['=', '<', '>']) => {
                                Val::from(format!("{s}*"))
                            }
                            v => v.clone(),
                        };
                        calc::Rule::new(&want).fits(data.at(r, k))
                    })
                });
                if ok {
                    out.push(col.map_or(Val::Double(1.0), |k| data.at(r, k).clone()));
                }
            }
            if f == F::dget {
                return match &out[..] {
                    [] => Err(VALUE),
                    [v] => Ok(X::V(v.clone())),
                    _ => Err(NUM),
                };
            }
            let g = match f {
                F::dsum => F::sum,
                F::daverage => F::average,
                F::dcount => F::count,
                F::dcounta => F::counta,
                F::dmax => F::max,
                F::dmin => F::min,
                F::dproduct => F::product,
                F::dstdev => F::stdev,
                F::dstdevp => F::stdevp,
                F::dvar => F::var,
                _ => F::varp,
            };
            calc::apply(
                vm,
                at,
                g,
                vec![X::A(Rc::new(Grid {
                    rows: out.len(),
                    cols: 1,
                    v: out,
                }))],
            )
        }

        F::unique | F::sort | F::filter => {
            let g = grab!(0);
            let ask = if f == F::filter { Some(grab!(1)) } else { None };
            let across = match (&ask, f) {
                (Some(a), _) => !(a.cols == 1 && a.rows == g.rows),
                (_, F::unique) => yes_or!(1, false),
                _ => yes_or!(3, false),
            };
            let g = if across { g.turned() } else { g };
            let mut rows = g.lines();
            match f {
                F::unique => {
                    let mut o: Vec<(Vec<Val>, usize)> = vec![];
                    for x in rows {
                        match o.iter_mut().find(|y| {
                            y.0.iter().zip(&x).all(|(a, b)| {
                                matches!(a, Val::Empty) == matches!(b, Val::Empty)
                                    && calc::compare(a, b).is_eq()
                            })
                        }) {
                            Some(y) => y.1 += 1,
                            None => o.push((x, 1)),
                        }
                    }
                    let once = yes_or!(2, false);
                    rows = o
                        .into_iter()
                        .filter(|x| !once || x.1 == 1)
                        .map(|x| x.0)
                        .collect();
                }
                F::sort => {
                    let keys = if has(1) {
                        grab!(1).numbers()?
                    } else {
                        vec![1.0]
                    };
                    let ways = if has(2) {
                        grab!(2).numbers()?
                    } else {
                        vec![1.0]
                    };
                    if keys.iter().any(|k| *k < 1.0 || *k as usize > g.cols)
                        || ways.iter().any(|w| w.abs() != 1.0)
                        || ways.len() != 1 && ways.len() != keys.len()
                    {
                        return Err(VALUE);
                    }
                    rows.sort_by(|a, b| {
                        keys.iter()
                            .enumerate()
                            .map(|(i, k)| {
                                ranked(
                                    &a[*k as usize - 1],
                                    &b[*k as usize - 1],
                                    ways[if ways.len() == 1 { 0 } else { i }] < 0.0,
                                )
                            })
                            .find(|o| o.is_ne())
                            .unwrap_or(std::cmp::Ordering::Equal)
                    });
                }
                _ => {
                    let ask = ask.unwrap();
                    if ask.v.len() != rows.len() || ask.rows != 1 && ask.cols != 1 {
                        return Err(VALUE);
                    }
                    let keep: Vec<bool> = ask.v.iter().map(truth).collect::<R<_>>()?;
                    let mut k = keep.into_iter();
                    rows.retain(|_| k.next().unwrap());
                }
            }
            if rows.is_empty() {
                return if f == F::filter && has(2) {
                    Ok(l[2].clone())
                } else {
                    Err(CALC)
                };
            }
            block(rows, across)
        }
        F::sortby => {
            let g = grab!(0);
            let mut keys = vec![];
            let mut i = 1;
            while i < l.len() {
                let k = grab!(i);
                let down = match l.get(i + 1) {
                    Some(x) if calc::dims(x) == (1, 1) => {
                        i += 1;
                        num_or!(i, 1.0) < 0.0
                    }
                    _ => false,
                };
                i += 1;
                keys.push((k, down));
            }
            let across =
                keys.first().ok_or(VALUE)?.0.rows == 1 && g.rows != 1 || g.rows == 1 && g.cols > 1;
            let n = if across { g.cols } else { g.rows };
            if keys.iter().any(|k| k.0.v.len() != n) {
                return Err(VALUE);
            }
            let rows = if across { g.turned() } else { g }.lines();
            let mut order: Vec<usize> = (0..n).collect();
            order.sort_by(|a, b| {
                keys.iter()
                    .map(|(k, down)| ranked(&k.v[*a], &k.v[*b], *down))
                    .find(|o| o.is_ne())
                    .unwrap_or(std::cmp::Ordering::Equal)
            });
            block(order.into_iter().map(|i| rows[i].clone()).collect(), across)
        }
        F::take | F::drop => {
            let g = grab!(0);
            let part = |n: usize, k: Option<f64>| -> R<std::ops::Range<usize>> {
                let Some(k) = k.map(f64::trunc) else {
                    return Ok(0..n);
                };
                let m = (k.abs() as usize).min(n);
                let r = if (f == F::take) == (k >= 0.0) {
                    if f == F::take { 0..m } else { 0..n - m }
                } else if f == F::take {
                    n - m..n
                } else {
                    m..n
                };
                if r.is_empty() { Err(CALC) } else { Ok(r) }
            };
            let (r, c) = (
                if has(1) {
                    Some(calc::num(&val!(1))?)
                } else {
                    None
                },
                if has(2) {
                    Some(calc::num(&val!(2))?)
                } else {
                    None
                },
            );
            let (r, c) = (part(g.rows, r)?, part(g.cols, c)?);
            block(
                r.map(|i| c.clone().map(|j| g.at(i, j).clone()).collect())
                    .collect(),
                false,
            )
        }
        F::chooserows | F::choosecols => {
            let g = grab!(0);
            let g = if f == F::choosecols { g.turned() } else { g };
            let mut o = vec![];
            for i in 1..l.len() {
                for k in grab!(i).numbers()? {
                    let k = k.trunc();
                    if k == 0.0 || k.abs() as usize > g.rows {
                        return Err(VALUE);
                    }
                    let k = if k < 0.0 {
                        g.rows - k.abs() as usize
                    } else {
                        k as usize - 1
                    };
                    o.push((0..g.cols).map(|c| g.at(k, c).clone()).collect());
                }
            }
            block(o, f == F::choosecols)
        }
        F::vstack | F::hstack => {
            let turn = f == F::hstack;
            let mut o: Vec<Vec<Val>> = vec![];
            for i in 0..l.len() {
                let g = grab!(i);
                o.extend(if turn { g.turned() } else { g }.lines());
            }
            let w = o.iter().map(Vec::len).max().unwrap_or(0);
            o.iter_mut().for_each(|r| r.resize(w, Val::Err(NA)));
            block(o, turn)
        }
        F::torow | F::tocol => {
            let g = grab!(0);
            let skip = num_or!(1, 0.0) as i32;
            let g = if yes_or!(2, false) { g.turned() } else { g };
            let v: Vec<Val> =
                g.v.into_iter()
                    .filter(|v| {
                        !(skip & 1 == 1 && matches!(v, Val::Empty)
                            || skip & 2 == 2 && matches!(v, Val::Err(_)))
                    })
                    .collect();
            if v.is_empty() {
                return Err(CALC);
            }
            block(vec![v], f == F::tocol)
        }
        F::wraprows | F::wrapcols => {
            let g = grab!(0);
            let k = calc::num(&val!(1))?.trunc();
            if g.rows != 1 && g.cols != 1 {
                return Err(VALUE);
            }
            if k < 1.0 {
                return Err(NUM);
            }
            let k = (k as usize).min(g.v.len().max(1));
            let pad = if has(2) { val!(2) } else { Val::Err(NA) };
            let mut o: Vec<Vec<Val>> = g.v.chunks(k).map(<[Val]>::to_vec).collect();
            o.iter_mut().for_each(|r| r.resize(k, pad.clone()));
            block(o, f == F::wrapcols)
        }
        F::expand => {
            let g = grab!(0);
            let (r, c) = (
                num_or!(1, g.rows as f64).trunc(),
                num_or!(2, g.cols as f64).trunc(),
            );
            if r < g.rows as f64 || c < g.cols as f64 {
                return Err(VALUE);
            }
            if r * c > 5e6 {
                return Err(NUM);
            }
            let pad = if has(3) {
                single_any(vm, at, &l[3])?
            } else {
                Val::Err(NA)
            };
            block(
                (0..r as usize)
                    .map(|i| {
                        (0..c as usize)
                            .map(|j| {
                                if i < g.rows && j < g.cols {
                                    g.at(i, j).clone()
                                } else {
                                    pad.clone()
                                }
                            })
                            .collect()
                    })
                    .collect(),
                false,
            )
        }
        F::trimrange => {
            let X::R(s, a) = *need(0)? else {
                return Ok(need(0)?.clone());
            };
            calc::fresh(vm, s, &a, at.deep)?;
            let Some(b) = vm.w.sheets[s].clip(&a) else {
                return Err(REF);
            };
            let (rows, cols) = (num_or!(1, 3.0) as i32, num_or!(2, 3.0) as i32);
            let full: Vec<(u32, u32)> = (b.r0..=b.r1)
                .flat_map(|r| (b.c0..=b.c1).map(move |c| (r, c)))
                .filter(|(r, c)| {
                    let x = vm.w.sheets[s].cell(*r, *c);
                    !matches!(x.v, Val::Empty) || x.f.is_some()
                })
                .collect();
            let (Some(r0), Some(r1), Some(c0), Some(c1)) = (
                full.iter().map(|x| x.0).min(),
                full.iter().map(|x| x.0).max(),
                full.iter().map(|x| x.1).min(),
                full.iter().map(|x| x.1).max(),
            ) else {
                return Err(REF);
            };
            Ok(X::R(
                s,
                Area {
                    r0: if rows & 1 == 1 { r0 } else { a.r0 },
                    r1: if rows & 2 == 2 { r1 } else { a.r1 },
                    c0: if cols & 1 == 1 { c0 } else { a.c0 },
                    c1: if cols & 2 == 2 { c1 } else { a.c1 },
                },
            ))
        }
        F::randarray => {
            let (r, c, lo, hi, whole) = (
                num_or!(0, 1.0),
                num_or!(1, 1.0),
                num_or!(2, 0.0),
                num_or!(3, 1.0),
                yes_or!(4, false),
            );
            if r < 1.0 || c < 1.0 || r * c > 5e6 || lo > hi {
                return Err(VALUE);
            }
            block(
                (0..r as usize)
                    .map(|_| {
                        (0..c as usize)
                            .map(|_| {
                                let x = vm.random();
                                Val::Double(if whole {
                                    lo.ceil() + (x * (hi.floor() - lo.ceil() + 1.0)).floor()
                                } else {
                                    lo + x * (hi - lo)
                                })
                            })
                            .collect()
                    })
                    .collect(),
                false,
            )
        }
        F::percentof => {
            let (a, b) = (
                calc::numbers(vm, at, &l[..1])?.iter().sum::<f64>(),
                calc::numbers(vm, at, need(1).map(std::slice::from_ref)?)?
                    .iter()
                    .sum::<f64>(),
            );
            if b == 0.0 { Err(DIV0) } else { done(a / b) }
        }

        F::textsplit | F::textbefore | F::textafter => {
            let s: Vec<char> = text(&val!(0))?.chars().collect();
            let marks = |vm: &mut Vm, i: usize| -> R<Vec<Vec<char>>> {
                if has(i) {
                    grab(vm, at, &l[i])?
                        .v
                        .iter()
                        .map(|v| Ok(text(v)?.chars().collect()))
                        .collect()
                } else {
                    Ok(vec![])
                }
            };
            let by = marks(vm, 1)?;
            let fold = |i: usize, vm: &mut Vm| -> R<bool> {
                if has(i) {
                    Ok(calc::num(&single(vm, at, &l[i])?)? == 1.0)
                } else {
                    Ok(false)
                }
            };
            // Where any of the marks stands: from and to. The longest one at a place counts.
            let find = |s: &[char], by: &[Vec<char>], fold: bool| -> Vec<(usize, usize)> {
                let same =
                    |a: char, b: char| a == b || fold && a.to_lowercase().eq(b.to_lowercase());
                let (mut o, mut i) = (vec![], 0);
                while i < s.len() {
                    let n = by
                        .iter()
                        .filter(|m| {
                            !m.is_empty()
                                && s.len() - i >= m.len()
                                && s[i..].iter().zip(*m).all(|(a, b)| same(*a, *b))
                        })
                        .map(Vec::len)
                        .max();
                    match n {
                        Some(n) => {
                            o.push((i, i + n));
                            i += n
                        }
                        None => i += 1,
                    }
                }
                o
            };
            let str = |c: &[char]| Val::from(c.iter().collect::<String>());
            if f != F::textsplit {
                let (k, ends, low) = (
                    num_or!(2, 1.0).trunc(),
                    num_or!(4, 0.0) == 1.0,
                    fold(3, vm)?,
                );
                if k == 0.0 || by.is_empty() {
                    return Err(VALUE);
                }
                if by.iter().any(Vec::is_empty) {
                    let before = (k > 0.0) == (f == F::textbefore);
                    return Ok(X::V(if before { "".into() } else { str(&s) }));
                }
                let mut all = find(&s, &by, low);
                if ends {
                    if k > 0.0 {
                        all.push((s.len(), s.len()))
                    } else {
                        all.insert(0, (0, 0))
                    }
                }
                let i = if k > 0.0 {
                    k as usize - 1
                } else {
                    all.len().wrapping_sub(k.abs() as usize)
                };
                return match all.get(i) {
                    Some(m) => Ok(X::V(str(if f == F::textbefore {
                        &s[..m.0]
                    } else {
                        &s[m.1..]
                    }))),
                    None if has(5) => Ok(l[5].clone()),
                    None => Err(NA),
                };
            }
            let down = marks(vm, 2)?;
            let (skip, low) = (yes_or!(3, false), fold(4, vm)?);
            let pad = if has(5) {
                single_any(vm, at, &l[5])?
            } else {
                Val::Err(NA)
            };
            let cut = |s: &[char], by: &[Vec<char>]| -> Vec<Vec<char>> {
                let mut from = 0;
                let mut o = vec![];
                for (a, b) in find(s, by, low) {
                    o.push(s[from..a].to_vec());
                    from = b;
                }
                o.push(s[from..].to_vec());
                o.retain(|x| !skip || !x.is_empty());
                o
            };
            let mut o: Vec<Vec<Val>> = cut(&s, &down)
                .iter()
                .map(|r| cut(r, &by).iter().map(|c| str(c)).collect())
                .collect();
            let w = o.iter().map(Vec::len).max().unwrap_or(0);
            o.iter_mut().for_each(|r| r.resize(w, pad.clone()));
            block(o, false)
        }
        F::regexextract => {
            let s: Vec<char> = text(&val!(0))?.chars().collect();
            let (mode, r) = (
                num_or!(2, 0.0) as i32,
                regex(&text(&val!(1))?, num_or!(3, 0.0))?,
            );
            let all = hits(&r, &s);
            let str = |m: &Option<(usize, usize)>| {
                m.map_or(Val::from(""), |(a, b)| {
                    s[a..b].iter().collect::<String>().into()
                })
            };
            let first = all.first().ok_or(NA)?;
            match mode {
                0 => Ok(X::V(str(&first[0]))),
                1 => block(vec![all.iter().map(|c| str(&c[0])).collect()], false),
                2 => {
                    if first.len() < 2 {
                        Err(NA)
                    } else {
                        block(vec![first[1..].iter().map(str).collect()], false)
                    }
                }
                _ => Err(VALUE),
            }
        }
        F::arraytotext => {
            let g = grab!(0);
            let strict = num_or!(1, 0.0) == 1.0;
            let rows: Vec<String> = g
                .lines()
                .iter()
                .map(|r| {
                    r.iter()
                        .map(|v| as_text(v, strict))
                        .collect::<Vec<_>>()
                        .join(if strict { "," } else { ", " })
                })
                .collect();
            Ok(X::V(
                if strict {
                    format!("{{{}}}", rows.join(";"))
                } else {
                    rows.join(", ")
                }
                .into(),
            ))
        }
        F::hyperlink => Ok(if has(1) {
            l[1].clone()
        } else {
            need(0)?.clone()
        }),
        F::sheets if l.is_empty() => done(vm.w.books[at.book].sheets.len() as f64),
        F::sheet => {
            let s = match l.first() {
                None => at.sheet,
                Some(X::R(s, _)) => *s,
                Some(_) => {
                    let t = text(&val!(0))?;
                    vm.w.find_sheet(at.book, &t).ok_or(NA)?
                }
            };
            done(
                vm.w.books[at.book]
                    .sheets
                    .iter()
                    .position(|x| *x == s)
                    .ok_or(NA)? as f64
                    + 1.0,
            )
        }
        F::isformula | F::formulatext => {
            let X::R(s, a) = *need(0)? else {
                return Err(if f == F::isformula { VALUE } else { NA });
            };
            let a = if at.arr { a } else { Area::one(a.r0, a.c0) };
            if a.size() > 1_000_000 {
                return Err(NUM);
            }
            let one = |r: u32, c: u32| {
                let own = calc::own(vm.w.sheets[s].cell(r, c), r, c);
                match own {
                    _ if f == F::isformula => own.is_some().into(),
                    Some(f) => format!("={}", f.text).into(),
                    None => Val::Err(NA),
                }
            };
            block(
                (a.r0..=a.r1)
                    .map(|r| (a.c0..=a.c1).map(|c| one(r, c)).collect())
                    .collect(),
                false,
            )
        }
        F::cell => {
            let what = text(&val!(0))?.to_lowercase();
            let (s, a) = match l.get(1) {
                Some(X::R(s, a)) => (*s, *a),
                None => (at.sheet, Area::one(at.r, at.c)),
                _ => return Err(VALUE),
            };
            let v = single(vm, at, &X::R(s, Area::one(a.r0, a.c0)));
            Ok(X::V(match &what[..] {
                "address" => format!("${}${}", crate::book::col_name(a.c0), a.r0 + 1).into(),
                "row" => Val::Double(a.r0 as f64 + 1.0),
                "col" => Val::Double(a.c0 as f64 + 1.0),
                "contents" => match v? {
                    Val::Empty => 0.0.into(),
                    v => v,
                },
                "type" => match v {
                    Ok(Val::Empty) => "b",
                    Ok(Val::Str(_)) => "l",
                    _ => "v",
                }
                .into(),
                _ => return Err(UNKNOWN),
            }))
        }
        F::anchorarray => {
            let X::R(s, a) = *need(0)? else {
                return Err(REF);
            };
            calc::fresh(vm, s, &Area::one(a.r0, a.c0), at.deep)?;
            match calc::own(vm.w.sheets[s].cell(a.r0, a.c0), a.r0, a.c0) {
                Some(f) if f.spill => Ok(X::R(s, f.array.get().ok_or(REF)?)),
                _ => Err(REF),
            }
        }
        _ => Err(UNKNOWN),
    }
}
/// One value, where an error is a value too.
fn single_any(vm: &mut Vm, at: &At, x: &X) -> R<Val> {
    match single(vm, at, x) {
        Err(e) if e > 0 => Ok(Val::Err(e)),
        v => v,
    }
}
/// Which comes first when sorted; empty cells always go last.
fn ranked(a: &Val, b: &Val, down: bool) -> std::cmp::Ordering {
    let none = |v: &Val| matches!(v, Val::Empty);
    if none(a) || none(b) {
        return none(a).cmp(&none(b));
    }
    let o = calc::compare(a, b);
    if down { o.reverse() } else { o }
}

// ---- Functions made in formulas ----

/// Works out a function of a formula with its arguments.
pub fn run(vm: &mut Vm, at: &At, f: &Lam, args: Vec<X>) -> R<X> {
    vm.tick().or(Err(UNKNOWN))?;
    match f {
        Lam::Own(f) => calc::apply(
            vm,
            &At {
                arr: true,
                ..at.clone()
            },
            *f,
            args,
        ),
        Lam::Made(made, lets) => {
            let (names, body) = &**made;
            if args.len() > names.len() || args.len() < names.iter().filter(|n| !n.1).count() {
                return Err(VALUE);
            }
            // Deep enough for sums of long lists, and still within the stack.
            if at.calls > 200 {
                return Err(NUM);
            }
            let mut lets = lets.clone();
            let mut args = args.into_iter();
            lets.extend(
                names
                    .iter()
                    .map(|n| (n.0.clone(), args.next().unwrap_or(X::V(Val::Missing)))),
            );
            calc::eval(
                vm,
                &mut At {
                    lets,
                    calls: at.calls + 1,
                    ..at.clone()
                },
                body,
            )
        }
    }
}
/// MAP, REDUCE and the others that run a function over a block.
pub fn over(vm: &mut Vm, at: &mut At, f: F, a: &[Fx]) -> R<X> {
    let (last, first) = a.split_last().ok_or(VALUE)?;
    let was = std::mem::replace(&mut at.arr, true);
    let mut l = vec![];
    for e in first {
        l.push(calc::quiet(calc::eval(vm, at, e))?);
    }
    let g = calc::eval(vm, at, last);
    at.arr = was;
    let X::L(g) = g? else { return Err(VALUE) };
    let at = &At {
        arr: true,
        ..at.clone()
    };
    let one = |vm: &mut Vm, args: Vec<X>| -> R<Val> {
        match run(vm, at, &g, args) {
            Ok(x) if calc::dims(&x) != (1, 1) => Err(CALC),
            Ok(x) => single_any(vm, at, &x),
            Err(e) if e > 0 => Ok(Val::Err(e)),
            Err(e) => Err(e),
        }
    };
    // Cells go in as what they are, so that OFFSET and its like can use them.
    let part = |x: &X, r: usize, c: usize| match x {
        X::R(s, a) => X::R(*s, Area::one(a.r0 + r as u32, a.c0 + c as u32)),
        X::A(g) => X::V(g.at(r, c).clone()),
        x => x.clone(),
    };
    let limit = |n: usize| if n > 1_000_000 { Err(NUM) } else { Ok(()) };
    match f {
        F::map => {
            let (rows, cols) = l
                .iter()
                .map(calc::dims)
                .fold((0, 0), |a, b| (a.0.max(b.0), a.1.max(b.1)));
            limit(rows * cols)?;
            let mut v = vec![];
            for r in 0..rows {
                for c in 0..cols {
                    if l.iter().any(|x| {
                        let d = calc::dims(x);
                        r >= d.0 || c >= d.1
                    }) {
                        v.push(Val::Err(NA));
                        continue;
                    }
                    v.push(one(vm, l.iter().map(|x| part(x, r, c)).collect())?);
                }
            }
            Ok(X::A(Rc::new(Grid { rows, cols, v })))
        }
        F::reduce | F::scan => {
            let (mut sum, x) = match &l[..] {
                [a, x] => (a.clone(), x),
                _ => return Err(VALUE),
            };
            let (rows, cols) = calc::dims(x);
            limit(rows * cols)?;
            let none = matches!(sum, X::V(Val::Missing));
            let mut o = vec![];
            for r in 0..rows {
                for c in 0..cols {
                    sum = if none && r + c == 0 {
                        part(x, 0, 0)
                    } else if f == F::scan {
                        X::V(one(vm, vec![sum, part(x, r, c)])?)
                    } else {
                        calc::quiet(run(vm, at, &g, vec![sum, part(x, r, c)]))?
                    };
                    if f == F::scan {
                        o.push(single_any(vm, at, &sum)?);
                    }
                }
            }
            if f == F::reduce {
                Ok(sum)
            } else {
                Ok(X::A(Rc::new(Grid { rows, cols, v: o })))
            }
        }
        F::byrow | F::bycol => {
            let [x] = &l[..] else { return Err(VALUE) };
            let (rows, cols) = calc::dims(x);
            let n = if f == F::byrow { rows } else { cols };
            limit(n)?;
            let mut v = vec![];
            for i in 0..n {
                let line = calc::cut(
                    vm,
                    at,
                    x,
                    if f == F::byrow { (i, 1) } else { (0, rows) },
                    if f == F::byrow { (0, cols) } else { (i, 1) },
                )?;
                v.push(one(vm, vec![line])?);
            }
            Ok(X::A(Rc::new(if f == F::byrow {
                Grid {
                    rows: n,
                    cols: 1,
                    v,
                }
            } else {
                Grid {
                    rows: 1,
                    cols: n,
                    v,
                }
            })))
        }
        _ => {
            let [r, c] = &l[..] else { return Err(VALUE) };
            let (rows, cols) = (
                calc::num(&single(vm, at, r)?)?,
                calc::num(&single(vm, at, c)?)?,
            );
            if rows < 1.0 || cols < 1.0 {
                return Err(VALUE);
            }
            let (rows, cols) = (rows as usize, cols as usize);
            limit(rows.saturating_mul(cols))?;
            let mut v = vec![];
            for r in 1..=rows {
                for c in 1..=cols {
                    v.push(one(
                        vm,
                        vec![X::V(Val::Double(r as f64)), X::V(Val::Double(c as f64))],
                    )?);
                }
            }
            Ok(X::A(Rc::new(Grid { rows, cols, v })))
        }
    }
}
/// The name of a function that is given to another one, as in BYROW(A1:B9,SUM).
pub fn named(n: &str) -> R<X> {
    match F::lookup_name(&n.replace('.', "_")) {
        F::other => Err(NAME),
        f => Ok(X::L(Rc::new(Lam::Own(f)))),
    }
}
