//! Dates as VBA counts them, and number formats: `Format`, `TEXT` and what a cell shows.

use crate::value::{Val, number, parse};

/// Day number to year, month, day. Day 0 is 30 December 1899, as in VBA.
pub fn ymd(n: f64) -> (i32, u32, u32) {
    // Days since 1 March of the year 0, in 400 year eras.
    let z = n.floor() as i64 + 693_899;
    let era = z.div_euclid(146_097);
    let d = z.rem_euclid(146_097);
    let y = (d - d / 1460 + d / 36_524 - d / 146_096) / 365;
    let day = d - (365 * y + y / 4 - y / 100);
    let m = (5 * day + 2) / 153;
    let month = if m < 10 { m + 3 } else { m - 9 };
    ((y + era * 400 + (month <= 2) as i64) as i32, month as u32, (day - (153 * m + 2) / 5 + 1) as u32)
}
/// Year, month and day to a day number; months and days may run over.
pub fn serial(y: i32, m: i32, d: i32) -> f64 {
    let (y, m) = (y as i64 + (m as i64 - 1).div_euclid(12), (m as i64 - 1).rem_euclid(12) + 1);
    let y = if m <= 2 { y - 1 } else { y };
    let era = y.div_euclid(400);
    let yoe = y.rem_euclid(400);
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5;
    (era * 146_097 + yoe * 365 + yoe / 4 - yoe / 100 + doy + d as i64 - 1 - 693_899) as f64
}
/// Hour, minute, second of a day number.
pub fn hms(n: f64) -> (u32, u32, u32) {
    let s = (n.abs().fract() * 86400.0).round() as u32 % 86400;
    (s / 3600, s / 60 % 60, s % 60)
}
/// 1 for Sunday.
pub fn weekday(n: f64) -> i32 {
    (n.floor() as i64 - 1).rem_euclid(7) as i32 + 1
}
/// Rounds to the second, so that 23:59:59.9999 is the next day.
fn tidy(n: f64) -> f64 {
    (n * 86400.0).round() / 86400.0
}

/// As CStr writes a date in the United States.
pub fn date_text(n: f64) -> String {
    let n = tidy(n);
    let time = apply_date(n, "h:mm:ss AM/PM");
    if n.floor() == 0.0 {
        return time;
    }
    let (y, m, d) = ymd(n);
    let day = format!("{m}/{d}/{y}");
    if n.fract() == 0.0 { day } else { day + " " + &time }
}

pub const MONTHS: [&str; 12] = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
pub const DAYS: [&str; 7] = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

/// Reads dates and times: 3/14/2024, 2024-03-14, 14 March 2024, Mar 14, 2024 9:30 PM, 13:45.
pub fn read_date(s: &str) -> Option<f64> {
    let (mut nums, mut month, mut time, mut half, mut year_first) = (vec![], None, None, None, false);
    let s = s.trim().replace(['T', 't'], if s.len() > 10 && s.as_bytes().get(4) == Some(&b'-') { " " } else { "T" });
    for w in s.split([' ', ',']).filter(|w| !w.is_empty()) {
        let low = w.to_lowercase();
        let named = |l: &[&str]| l.iter().position(|m| low.len() >= 3 && m.to_lowercase().starts_with(low.trim_end_matches('.')));
        if w.contains(':') {
            let (t, h) = low.strip_suffix("pm").map(|t| (t, Some(12))).or(low.strip_suffix("am").map(|t| (t, Some(0)))).unwrap_or((&low, None));
            half = half.or(h);
            let p: Vec<f64> = t.trim_end_matches('z').split(':').map(|x| x.parse().ok()).collect::<Option<_>>()?;
            if p.len() > 3 || p.len() < 2 || time.is_some() || p[0] > 23.0 || p[1] > 59.0 || p.get(2).is_some_and(|s| *s >= 60.0) || p.iter().any(|v| *v < 0.0) {
                return None;
            }
            time = Some((p[0], p[1] * 60.0 + p.get(2).unwrap_or(&0.0)));
        } else if low == "am" || low == "pm" {
            half = Some(if low == "pm" { 12 } else { 0 });
        } else if let Some(m) = named(&MONTHS) {
            month = Some(m as i32 + 1);
        } else if named(&DAYS).is_some() {
        } else {
            for (i, p) in w.split(['/', '-', '.']).enumerate() {
                match p.parse::<i32>() {
                    Ok(n) if n >= 0 => {
                        year_first |= nums.is_empty() && i == 0 && p.len() == 4;
                        nums.push((n, p.len()));
                    }
                    _ => month = Some(MONTHS.iter().position(|m| p.len() >= 3 && m.to_lowercase().starts_with(&p.to_lowercase()))? as i32 + 1),
                }
            }
        }
    }
    let time = match time {
        None if half.is_some() => return None,
        None => 0.0,
        Some((h, _)) if half.is_some() && (h > 12.0 || h == 0.0) => return None,
        Some((h, rest)) => ((half.map_or(h, |x| h % 12.0 + x as f64)) * 3600.0 + rest) / 86400.0,
    };
    if nums.is_empty() && month.is_none() {
        return (s.contains(':')).then_some(time);
    }
    let now = || ymd(now()).0;
    let full = |(y, len): (i32, usize)| if len > 2 { y } else if y < 30 { 2000 + y } else { 1900 + y };
    let (y, m, d) = match (month, &nums[..]) {
        (Some(m), [a, b]) if year_first || a.0 > 31 => (full(*a), m, b.0),
        (Some(m), [a, b]) => (full(*b), m, a.0),
        (Some(m), [a]) if a.1 > 2 || a.0 > 31 => (full(*a), m, 1),
        (Some(m), [a]) => (now(), m, a.0),
        (None, [a, b, c]) if year_first => (a.0, b.0, c.0),
        // Month first, as in the United States, unless it cannot be one.
        (None, [a, b, c]) if a.0 > 12 => (full(*c), b.0, a.0),
        (None, [a, b, c]) => (full(*c), a.0, b.0),
        (None, [a, b]) if b.1 == 4 => (b.0, a.0, 1),
        (None, [a, b]) if a.0 > 12 => (now(), b.0, a.0),
        (None, [a, b]) => (now(), a.0, b.0),
        _ => return None,
    };
    let n = serial(y, m, d);
    ((1..=12).contains(&m) && d >= 1 && ymd(n) == (y, m as u32, d as u32) && (100..10000).contains(&y)).then_some(if n < 0.0 { n - time } else { n + time })
}

#[cfg(not(target_arch = "wasm32"))]
pub fn now() -> f64 {
    let s = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map_or(0.0, |d| d.as_secs_f64());
    25569.0 + (s + zone()) / 86400.0
}
/// Seconds that the clock on the wall is ahead of UTC.
#[cfg(windows)]
fn zone() -> f64 {
    #[link(name = "kernel32")]
    unsafe extern "system" {
        fn GetLocalTime(t: *mut [u16; 8]);
        fn GetSystemTime(t: *mut [u16; 8]);
    }
    let (mut a, mut b) = ([0u16; 8], [0u16; 8]);
    unsafe {
        GetSystemTime(&mut b);
        GetLocalTime(&mut a);
    }
    let n = |t: [u16; 8]| serial(t[0] as i32, t[1] as i32, t[3] as i32) * 1440.0 + t[4] as f64 * 60.0 + t[5] as f64;
    // Zones are whole quarters of an hour.
    ((n(a) - n(b)) / 15.0).round() * 900.0
}
#[cfg(all(not(windows), not(target_arch = "wasm32")))]
fn zone() -> f64 {
    let o = std::process::Command::new("date").arg("+%z").output().ok().and_then(|o| String::from_utf8(o.stdout).ok()).unwrap_or_default();
    let n: i32 = o.trim().parse().unwrap_or(0);
    ((n / 100 * 60 + n % 100) * 60) as f64
}
#[cfg(target_arch = "wasm32")]
thread_local! { pub static CLOCK: std::cell::Cell<f64> = const { std::cell::Cell::new(45000.0) }; }
#[cfg(target_arch = "wasm32")]
pub fn now() -> f64 {
    CLOCK.get()
}

/// Splits a format into its sections at `;`, outside quotes.
fn sections(f: &str) -> Vec<String> {
    let (mut o, mut quote, mut skip) = (vec![String::new()], false, false);
    for c in f.chars() {
        if c == ';' && !quote && !skip {
            o.push(String::new());
            continue;
        }
        quote ^= c == '"' && !skip;
        skip = c == '\\' && !skip;
        o.last_mut().unwrap().push(c);
    }
    o
}

/// Does this format show a date or a time?
pub fn is_date(f: &str) -> bool {
    let (mut quote, mut skip, mut inside) = (false, false, false);
    for c in sections(f)[0].chars() {
        if skip {
            skip = false;
            continue;
        }
        match c {
            '"' => quote = !quote,
            '\\' | '_' | '*' if !quote => skip = true,
            '[' if !quote => inside = true,
            ']' => inside = false,
            // [h] and the like are times; [Red] and [$-409] are not.
            'h' | 'H' if inside => return true,
            'd' | 'D' | 'm' | 'M' | 'y' | 'Y' | 'h' | 'H' | 's' | 'S' if !quote && !inside => return true,
            '0' | '#' | '?' if !quote && !inside => return false,
            _ => {}
        }
    }
    false
}

/// A calendar format includes a date component, unlike time-only formats.
pub(crate) fn is_calendar_date(format: &str) -> bool {
    let (mut quote, mut skip, mut month, mut time) = (false, false, false, false);
    let mut chars = format.chars().peekable();
    while let Some(ch) = chars.next() {
        if skip {
            skip = false;
            continue;
        }
        match ch.to_ascii_lowercase() {
            '"' => quote = !quote,
            _ if quote => {}
            '\\' | '_' | '*' => skip = true,
            '[' => {
                if let Some(first) = chars.next() {
                    let mut elapsed = matches!(first.to_ascii_lowercase(), 'h' | 'm' | 's');
                    if first != ']' {
                        for ch in chars.by_ref().take_while(|ch| *ch != ']') {
                            elapsed &= ch.eq_ignore_ascii_case(&first);
                        }
                    }
                    time |= elapsed;
                }
            }
            'h' | 's' => time = true,
            'm' => {
                let mut count = 1;
                while chars.next_if(|ch| ch.eq_ignore_ascii_case(&'m')).is_some() {
                    count += 1;
                }
                if count >= 3 {
                    return true;
                }
                month = true;
            }
            'd' | 'y' => return true,
            ';' => break,
            _ => {}
        }
    }
    month && !time
}

/// Shows a value by a format, as a cell and TEXT() do. `vba` follows Format() where the two differ.
pub fn show(v: &Val, f: &str, vba: bool) -> String {
    let text = |v: &Val| match v {
        Val::Bool(b) if !vba => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Val::Err(n) => crate::calc::err_text(*n).into(),
        Val::Double(n) | Val::Date(n) if !vba => number(*n, 15),
        v => v.text().map_or(String::new(), |t| t.to_string()),
    };
    if f.is_empty() {
        return text(v);
    }
    let low = f.to_ascii_lowercase();
    let n = match v {
        Val::Str(s) if vba => match parse(s).or(read_date(s)) {
            Some(n) => n,
            None => return with_text(s, f, vba),
        },
        Val::Str(s) => return with_text(s, f, vba),
        Val::Err(_) | Val::Null => return text(v),
        Val::Bool(_) if !vba => return text(v),
        v => v.num().unwrap_or(0.0),
    };
    if vba {
        let named = match low.as_str() {
            "general number" => return text(&Val::Double(n)),
            "currency" => "$#,##0.00;($#,##0.00)",
            "fixed" => "0.00",
            "standard" => "#,##0.00",
            "percent" => "0.00%",
            "scientific" => "0.00E+00",
            "yes/no" => return if n != 0.0 { "Yes" } else { "No" }.into(),
            "true/false" => return if n != 0.0 { "True" } else { "False" }.into(),
            "on/off" => return if n != 0.0 { "On" } else { "Off" }.into(),
            "general date" => return date_text(n),
            "long date" => "dddd, mmmm d, yyyy",
            "medium date" => "dd-mmm-yy",
            "short date" => "m/d/yyyy",
            "long time" => "h:mm:ss AM/PM",
            "medium time" => "hh:mm AM/PM",
            "short time" => "hh:nn",
            _ => "",
        };
        if !named.is_empty() {
            return show(&Val::Double(n), named, true);
        }
    }
    let s = sections(f);
    let own = s.len() > 1 && s[0].contains(['<', '>', '=']) && s[0].contains('[');
    let (part, n) = if own {
        // [>=1000]0;0 picks the section by its condition.
        let hit = |p: &str| -> Option<bool> {
            let c = p.split('[').skip(1).filter_map(|c| c.split(']').next()).find(|c| c.starts_with(['<', '>', '=']))?;
            let at = c.find(|c: char| c.is_ascii_digit() || c == '-' || c == '.')?;
            let v: f64 = c[at..].parse().ok()?;
            Some(match &c[..at] { "<" => n < v, ">" => n > v, "<=" => n <= v, ">=" => n >= v, "=" => n == v, _ => n != v })
        };
        (s.iter().find(|p| hit(p) != Some(false)).unwrap_or(&s[0]), n)
    } else if n < 0.0 && s.len() > 1 && !(vba && s[1].is_empty()) {
        (&s[1], -n)
    } else if n == 0.0 && s.len() > 2 && !(vba && s[2].is_empty()) {
        (&s[2], n)
    } else {
        (&s[0], n)
    };
    if part.is_empty() {
        return if s.len() > 1 { String::new() } else { text(v) };
    }
    if is_date(part) || vba && part.contains(['n', 'w', 'q', 'c', 't']) && !part.contains(['0', '#', '"']) {
        if n < 0.0 && !vba {
            return "########".into();
        }
        return apply_date(n, part);
    }
    let bare = part.to_ascii_lowercase();
    if let Some(i) = bare.find("general") {
        let g = if n.abs() >= 1e11 || n != 0.0 && n.abs() < 1e-9 { number(n, 6) } else { let whole = number(n.trunc().abs(), 15).len(); number(n, if n.abs() >= 1.0 { 10usize.saturating_sub((whole + 1).min(9)) + whole } else { 9 }.max(1)) };
        return literal(&part[..i]) + &g + &literal(&part[i + 7..]);
    }
    apply_number(n, part, vba)
}

/// The fixed text in a part of a format.
fn literal(f: &str) -> String {
    let (mut o, mut it) = (String::new(), f.chars());
    while let Some(c) = it.next() {
        match c {
            '"' => o.extend(it.by_ref().take_while(|c| *c != '"')),
            '\\' => o.extend(it.next()),
            '_' => o.extend(it.next().map(|_| ' ')),
            '*' => drop(it.next()),
            '[' => {
                let t: String = it.by_ref().take_while(|c| *c != ']').collect();
                o += t.strip_prefix('$').map_or("", |t| t.split('-').next().unwrap());
            }
            c => o.push(c),
        }
    }
    o
}

fn with_text(s: &str, f: &str, vba: bool) -> String {
    let parts = sections(f);
    if vba {
        let low = f.to_ascii_lowercase();
        if f.contains(['@', '&', '<', '>']) {
            let (n, right) = (f.chars().filter(|c| matches!(c, '@' | '&')).count(), !f.contains('!'));
            let c: Vec<char> = if f.contains('<') { s.to_lowercase() } else if f.contains('>') { s.to_uppercase() } else { s.into() }.chars().collect();
            if n == 0 {
                return c.into_iter().collect();
            }
            let (mut o, mut i, mut slot) = (String::new(), 0, 0);
            let empty = if right { n.saturating_sub(c.len()) } else { 0 };
            for f in f.chars().filter(|c| !matches!(c, '<' | '>' | '!')) {
                if matches!(f, '@' | '&') {
                    match c.get(i).filter(|_| slot >= empty) {
                        Some(c) => {
                            o.push(*c);
                            i += 1;
                        }
                        None if f == '@' => o.push(' '),
                        None => {}
                    }
                    slot += 1;
                    if slot == n {
                        o.extend(&c[i.min(c.len())..]);
                    }
                } else {
                    o.push(f);
                }
            }
            return o;
        }
        let _ = low;
        return s.into();
    }
    let part = if parts.len() == 4 { &parts[3] } else { parts.iter().find(|p| p.contains('@')).map_or("", |p| p) };
    if part.is_empty() && parts.len() < 4 {
        return s.into();
    }
    part.split('@').map(literal).collect::<Vec<_>>().join(s)
}

fn apply_number(n: f64, f: &str, vba: bool) -> String {
    // Take it apart: fixed text, digits before and after the point, and what comes with them.
    let c: Vec<char> = f.chars().collect();
    let is = |c: char| matches!(c, '0' | '#' | '?');
    let (mut quote, mut skip, mut inside) = (false, false, false);
    let mut live = vec![false; c.len()];
    for (i, &x) in c.iter().enumerate() {
        if skip {
            skip = false;
            continue;
        }
        match x {
            '"' => quote = !quote,
            _ if quote => {}
            '\\' | '_' | '*' => skip = true,
            '[' => inside = true,
            ']' => inside = false,
            _ => live[i] = !inside,
        }
    }
    let at = |p: &dyn Fn(char) -> bool| (0..c.len()).filter(|&i| live[i] && p(c[i])).collect::<Vec<_>>();
    let slots = at(&is);
    if slots.is_empty() {
        return literal(f);
    }
    let (first, last) = (slots[0], slots[slots.len() - 1]);
    // Fractions: # ?/?
    if let Some(&bar) = at(&|c| c == '/').first() {
        let digits = c[bar + 1..].iter().take_while(|c| is(**c) || c.is_ascii_digit()).count();
        let fixed: String = c[bar + 1..bar + 1 + digits].iter().collect();
        let (whole, rest) = if slots.iter().any(|&i| i < bar && c[i..bar].contains(&' ')) { (n.abs().trunc(), n.abs().fract()) } else { (0.0, n.abs()) };
        let (p, q) = match fixed.parse::<u32>() {
            Ok(q) if q > 0 => ((rest * q as f64).round() as u32, q),
            _ => (1..10u32.pow(digits.min(4) as u32)).map(|q| ((rest * q as f64).round() as u32, q)).min_by(|a, b| ((rest - a.0 as f64 / a.1 as f64).abs()).total_cmp(&(rest - b.0 as f64 / b.1 as f64).abs())).unwrap_or((0, 1)),
        };
        let (whole, p) = if p == q && whole + p as f64 > 0.0 { (whole + 1.0, 0) } else { (whole, p) };
        let sign = if n < 0.0 { "-" } else { "" };
        return if p == 0 { format!("{sign}{whole}{}", " ".repeat(digits * 2 + 2)) } else if whole > 0.0 { format!("{sign}{whole} {p:>digits$}/{q:<digits$}") } else { format!("{sign}{p:>digits$}/{q:<digits$}") };
    }
    let percent = at(&|c| c == '%').len() as i32;
    let exp = (0..c.len().saturating_sub(1)).find(|&i| live[i] && matches!(c[i], 'E' | 'e') && matches!(c[i + 1], '+' | '-'));
    let point = at(&|c| c == '.').into_iter().find(|&i| exp.is_none_or(|e| i < e));
    let end = exp.unwrap_or(last + 1);
    let whole: Vec<usize> = slots.iter().copied().filter(|&i| i < point.unwrap_or(end)).collect();
    let part: Vec<usize> = point.map_or(vec![], |p| slots.iter().copied().filter(|&i| i > p && i < end).collect());
    let commas = at(&|c| c == ',');
    let whole_end = whole.last().copied().unwrap_or(first);
    let group = commas.iter().any(|&i| i > first && i < whole_end);
    // Commas right behind the digits each mean a thousand less.
    let tail = if part.is_empty() { whole_end } else { part[part.len() - 1] };
    let less = (tail + 1..c.len()).take_while(|&i| c[i] == ',' && live[i]).count() + if part.is_empty() { 0 } else { (whole_end + 1..point.unwrap()).filter(|&i| c[i] == ',').count() };
    let mut v = n.abs() * 100f64.powi(percent) / 1000f64.powi(less as i32);
    let mut power = 0;
    if exp.is_some() && v != 0.0 {
        let step = whole.len().max(1) as i32;
        power = v.log10().floor() as i32;
        power = if step > 1 { power.div_euclid(step) * step } else { power };
        v /= 10f64.powi(power);
        if format!("{v:.*}", part.len()).parse::<f64>().unwrap_or(v) >= 10f64.powi(step) {
            v /= 10f64.powi(step);
            power += step;
        }
    }
    // Rounds what 15 digits show, halves away from zero: 1.005 is 1.01 here.
    let s = round_text(v, part.len());
    let (w, p) = s.split_once('.').unwrap_or((&s, ""));
    let w = if w == "0" { "" } else { w };
    let need = whole.iter().position(|&i| c[i] != '#').map_or(0, |i| whole.len() - i);
    let mut digits: Vec<char> = w.chars().collect();
    while digits.len() < need {
        let i = whole.len() - digits.len() - 1;
        digits.insert(0, if c[whole[i]] == '?' { ' ' } else { '0' });
    }
    let minus = n < 0.0 && (s.bytes().any(|c| (b'1'..=b'9').contains(&c)) || vba);
    let mut o = String::new();
    if minus {
        o.push('-');
    }
    o += &literal(&c[..first].iter().filter(|c| **c != ',' || !group).collect::<String>().replace('.', if point.is_some_and(|p| p < first) { "" } else { "." }));
    // Digits go to their places from the right; the first place takes what is left.
    let extra = digits.len().saturating_sub(whole.len());
    let mut k = 0;
    let total = digits.len();
    let push = |o: &mut String, k: &mut usize| {
        o.push(digits[*k]);
        *k += 1;
        let left = total - *k;
        if group && left > 0 && left.is_multiple_of(3) && digits[*k - 1] != ' ' {
            o.push(',');
        }
    };
    let mut i = first;
    if whole.is_empty() {
        digits.iter().for_each(|d| o.push(*d));
    } else {
        for (j, &slot) in whole.iter().enumerate() {
            let gap: String = c[i..slot].iter().filter(|c| **c != ',').collect();
            o += &literal(&gap);
            i = slot + 1;
            if j == 0 {
                (0..extra).for_each(|_| push(&mut o, &mut k));
            }
            if whole.len() - j <= total - extra.min(total) && k < total && whole.len() - j <= total - k {
                push(&mut o, &mut k);
            }
        }
    }
    if let Some(pt) = point {
        if i < pt {
            o += &literal(&c[i..pt].iter().filter(|c| **c != ',').collect::<String>());
        }
        o.push('.');
        i = pt + 1;
        let p: Vec<char> = p.chars().collect();
        let keep = (0..part.len()).rev().find(|&j| p[j] != '0' || c[part[j]] != '#').map_or(0, |j| j + 1);
        for (j, &slot) in part.iter().enumerate() {
            o += &literal(&c[i..slot].iter().collect::<String>());
            i = slot + 1;
            if j < keep {
                let blank = c[slot] == '?' && p[j..].iter().all(|c| *c == '0');
                o.push(if blank { ' ' } else { p[j] });
            }
        }
    }
    if let Some(e) = exp {
        let zeros = c[e + 2..].iter().take_while(|c| is(**c)).count();
        o += &format!("{}{}{:0w$}", c[e], if power < 0 { "-" } else if c[e + 1] == '+' { "+" } else { "" }, power.abs(), w = zeros);
        i = e + 2 + zeros;
    }
    i += (i..c.len()).take_while(|&i| c[i] == ',' && live[i]).count();
    o += &literal(&c[i..].iter().collect::<String>());
    o
}

/// `n`, which is not negative, with `d` digits after the point.
pub fn round_text(n: f64, d: usize) -> String {
    if n >= 1e15 || !n.is_finite() {
        return format!("{n:.d$}");
    }
    let whole = if n < 1.0 { 0 } else { n.log10().floor() as usize + 1 };
    let fine = 15usize.saturating_sub(whole);
    if d >= fine {
        let s = format!("{n:.fine$}");
        return if fine == 0 && d > 0 { s + "." + &"0".repeat(d) } else { s + &"0".repeat(d - fine) };
    }
    let mut s: Vec<u8> = format!("{n:.fine$}").into_bytes();
    let at = s.len() - (fine - d);
    let up = s[at] >= b'5';
    s.truncate(at);
    if d == 0 {
        s.pop();
    }
    if up {
        let mut i = s.len();
        loop {
            if i == 0 {
                s.insert(0, b'1');
                break;
            }
            i -= 1;
            match s[i] {
                b'.' => {}
                b'9' => s[i] = b'0',
                _ => {
                    s[i] += 1;
                    break;
                }
            }
        }
    }
    String::from_utf8(s).unwrap()
}

fn apply_date(n: f64, f: &str) -> String {
    let fine = f.contains(".0") || f.contains("ss.");
    let n = if fine { n } else { tidy(n) };
    let ((y, mo, d), (h, mi, s)) = (ymd(n), if fine { let t = n.fract() * 86400.0; ((t / 3600.0) as u32, (t / 60.0) as u32 % 60, t as u32 % 60) } else { hms(n) });
    let low = f.to_ascii_lowercase();
    let half = low.contains("am/pm") || low.contains("a/p") || low.contains("ampm");
    let h12 = if half { (h + 11) % 12 + 1 } else { h };
    let c: Vec<char> = f.chars().collect();
    let (mut o, mut i, mut after_hour) = (String::new(), 0, false);
    while i < c.len() {
        let x = c[i].to_ascii_lowercase();
        let run = c[i..].iter().take_while(|c| c.to_ascii_lowercase() == x).count();
        let rest: String = c[i..].iter().collect::<String>().to_ascii_lowercase();
        let two = |v: u32| if run >= 2 { format!("{v:02}") } else { v.to_string() };
        match x {
            '"' => {
                let t: String = c[i + 1..].iter().take_while(|c| **c != '"').collect();
                i += t.chars().count() + 2;
                o += &t;
                continue;
            }
            '\\' => {
                o.extend(c.get(i + 1));
                i += 2;
                continue;
            }
            '_' | '*' => {
                i += 2;
                continue;
            }
            '[' => {
                let t: String = c[i + 1..].iter().take_while(|c| **c != ']').collect();
                i += t.chars().count() + 2;
                let all = (n * 86400.0).round() as i64;
                match t.to_ascii_lowercase().as_str() {
                    "h" | "hh" => o += &format!("{:0w$}", all / 3600, w = t.len()),
                    "m" | "mm" => o += &format!("{:0w$}", all / 60, w = t.len()),
                    "s" | "ss" => o += &all.to_string(),
                    _ => {}
                }
                after_hour = t.starts_with(['h', 'H']);
                continue;
            }
            _ if rest.starts_with("am/pm") => {
                let up = c[i] == 'A' || !half;
                let t = if h < 12 { "AM" } else { "PM" };
                o += &if up { t.into() } else { t.to_lowercase() };
                i += 5;
                continue;
            }
            _ if rest.starts_with("ampm") => {
                o += if h < 12 { "AM" } else { "PM" };
                i += 4;
                continue;
            }
            _ if rest.starts_with("a/p") => {
                let t = if h < 12 { 'a' } else { 'p' };
                o.push(if c[i] == 'A' { t.to_ascii_uppercase() } else { t });
                i += 3;
                continue;
            }
            'y' => o += &if run <= 2 { format!("{:02}", y % 100) } else { format!("{y:04}") },
            'm' => {
                // Minutes stand next to hours or seconds.
                let next = c[i + run..].iter().find(|c| c.is_ascii_alphabetic()).map(|c| c.to_ascii_lowercase());
                if run <= 2 && (after_hour || next == Some('s')) {
                    o += &two(mi);
                } else {
                    let name = MONTHS[mo as usize - 1];
                    o += &match run { 1 | 2 => two(mo), 3 => name[..3].into(), 5 => name[..1].into(), _ => name.to_string() };
                }
            }
            'n' => o += &two(mi),
            'd' => {
                let name = DAYS[weekday(n) as usize - 1];
                o += &match run { 1 | 2 => two(d), 3 => name[..3].into(), _ => name.to_string() };
            }
            'h' => o += &two(h12),
            's' => o += &two(s),
            'w' => o += &weekday(n).to_string(),
            'q' => o += &((mo - 1) / 3 + 1).to_string(),
            'c' if run == 1 => o += &date_text(n),
            '.' if c.get(i + 1) == Some(&'0') => {
                let k = c[i + 1..].iter().take_while(|c| **c == '0').count();
                let t = n.fract() * 86400.0;
                o += &format!("{:.k$}", t.fract())[1..];
                i += 1 + k;
                continue;
            }
            _ => o.extend(&c[i..i + run]),
        }
        if x.is_ascii_alphabetic() {
            after_hour = x == 'h';
        }
        i += run;
    }
    o
}
