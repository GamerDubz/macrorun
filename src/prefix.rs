//! Formulas as Excel shows them and as its files hold them: newer functions and the names inside LET and LAMBDA have prefixes there.

use crate::names::F;
use std::borrow::Cow;

/// Functions that Excel writes as _xlfn.NAME, as Excel itself wrote them. FILTER and SORT have a longer prefix.
const NEW: &str = " ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT \
    BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT \
    CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST \
    F.DIST.RT F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE \
    GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS \
    MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTOF \
    PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY RANK.AVG RANK.EQ REDUCE REGEXEXTRACT \
    REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT \
    T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK \
    WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST ";
/// Those that take a function by its name.
const TAKERS: [&str; 7] = [
    "BYROW",
    "BYCOL",
    "MAP",
    "REDUCE",
    "SCAN",
    "MAKEARRAY",
    "GROUPBY",
];

fn is_new(name: &str) -> bool {
    NEW.contains(&format!(" {name} "))
}
fn of_word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '.' | '\\')
}
/// The end of a text or quoted name that starts at `i`.
fn past_quote(s: &str, i: usize) -> usize {
    let q = s.as_bytes()[i];
    s.as_bytes()[i + 1..]
        .iter()
        .position(|b| *b == q)
        .map_or(s.len(), |n| i + n + 2)
}
/// The arguments from just behind an opening bracket on: where each starts and ends.
fn arguments(s: &str, from: usize) -> (Vec<(usize, usize)>, usize) {
    let (mut o, mut deep, mut at, mut i) = (vec![], 0, from, from);
    let b = s.as_bytes();
    while i < b.len() {
        match b[i] {
            b'"' | b'\'' => {
                i = past_quote(s, i);
                continue;
            }
            b'(' | b'{' | b'[' => deep += 1,
            b')' if deep == 0 => {
                o.push((at, i));
                return (o, i + 1);
            }
            b')' | b'}' | b']' => deep -= 1,
            b',' if deep == 0 => {
                o.push((at, i));
                at = i + 1
            }
            _ => {}
        }
        i += 1;
    }
    o.push((at, s.len()));
    (o, s.len())
}
/// The names that LET and LAMBDA make in a formula.
fn own_names(s: &str) -> Vec<String> {
    let mut o = vec![];
    let up = s.to_ascii_uppercase();
    for (word, every) in [("LET(", 2), ("LAMBDA(", 1)] {
        for (i, _) in up.match_indices(word) {
            if s[..i].ends_with(of_word) && !s[..i].ends_with("_xlfn.") {
                continue;
            }
            let (l, _) = arguments(s, i + word.len());
            for (a, b) in l[..l.len() - 1].iter().step_by(every) {
                let n = s[*a..*b]
                    .trim()
                    .trim_start_matches('[')
                    .trim_end_matches(']')
                    .trim();
                if !n.is_empty() && n.chars().all(of_word) && !n.starts_with("_xl") {
                    o.push(n.to_lowercase());
                }
            }
        }
    }
    o
}

/// What the file holds. `flows`: the formula fills as many cells as it needs, where @ has a meaning.
pub fn stored(s: &str, flows: bool) -> Cow<'_, str> {
    let own = own_names(s);
    let up = s.to_ascii_uppercase();
    let takes = TAKERS.iter().any(|t| up.contains(t));
    let mut o = String::with_capacity(s.len() + 16);
    let (b, mut i) = (s.as_bytes(), 0);
    // Where what stands before a # began in the result.
    let mut start = 0;
    while i < b.len() {
        let c = s[i..].chars().next().unwrap();
        match c {
            '"' => {
                let end = past_quote(s, i);
                o += &s[i..end];
                i = end;
            }
            '\'' => {
                start = o.len();
                let end = past_quote(s, i);
                o += &s[i..end];
                i = end;
            }
            '[' => {
                let mut deep = 0;
                let end = s[i..]
                    .char_indices()
                    .find(|(_, c)| {
                        deep += (*c == '[') as i32 - (*c == ']') as i32;
                        deep == 0
                    })
                    .map_or(s.len(), |(n, _)| i + n + 1);
                let name = s[i + 1..end.max(i + 2) - 1].trim();
                if own.contains(&name.to_lowercase()) && o.trim_end().ends_with(['(', ',']) {
                    o += &format!("_xlop.{name}");
                } else {
                    o += &s[i..end];
                }
                i = end;
            }
            '#' if !s[i + 1..].starts_with(char::is_alphabetic)
                && o.ends_with(|c| of_word(c) || c == ')') =>
            {
                o.insert_str(start, "_xlfn.ANCHORARRAY(");
                o.push(')');
                i += 1;
            }
            '@' => {
                i += 1;
                if flows {
                    let end = operand(s, i);
                    o += &format!("_xlfn.SINGLE({})", stored(&s[i..end], true));
                    i = end;
                }
            }
            c if of_word(c) || c == '$' => {
                let end = s[i..]
                    .find(|c| !of_word(c) && c != '$')
                    .map_or(s.len(), |n| i + n);
                let word = &s[i..end];
                if !o.ends_with(['!', ':']) {
                    start = o.len();
                }
                let next = s[end..].trim_start();
                let big = word.to_ascii_uppercase();
                if own.contains(&word.to_lowercase()) && !o.ends_with('!') {
                    o += "_xlpm.";
                } else if next.starts_with('(') {
                    o += if big == "FILTER" || big == "SORT" {
                        "_xlfn._xlws."
                    } else if is_new(&big) {
                        "_xlfn."
                    } else {
                        ""
                    };
                } else if takes
                    && o.trim_end().ends_with(',')
                    && next.starts_with([')', ','])
                    && word.starts_with(char::is_alphabetic)
                    && F::lookup_name(&word.to_lowercase().replace('.', "_")) != F::other
                    && !matches!(&big[..], "TRUE" | "FALSE")
                {
                    o += "_xleta.";
                }
                o += word;
                i = end;
            }
            c => {
                o.push(c);
                i += c.len_utf8();
            }
        }
    }
    if o == s { s.into() } else { o.into() }
}
/// Where the part that an @ stands before ends.
fn operand(s: &str, from: usize) -> usize {
    let mut i = from;
    while i < s.len() {
        match s[i..].chars().next().unwrap() {
            '\'' => i = past_quote(s, i),
            '(' => i = arguments(s, i + 1).1,
            '[' => i += s[i..].find(']').map_or(s.len() - i, |n| n + 1),
            c if of_word(c) || matches!(c, '$' | '!' | ':' | '#') => i += c.len_utf8(),
            _ => break,
        }
    }
    i
}

/// What Excel shows of the text in a file.
pub fn shown(s: &str) -> Cow<'_, str> {
    if !s.contains("_xl") {
        return s.into();
    }
    let mut o = String::with_capacity(s.len());
    let mut i = 0;
    while i < s.len() {
        let r = &s[i..];
        let c = r.chars().next().unwrap();
        if matches!(c, '"' | '\'') {
            let end = past_quote(s, i);
            o += &s[i..end];
            i = end;
            continue;
        }
        if !of_word(c) {
            o.push(c);
            i += c.len_utf8();
            continue;
        }
        let end = r.find(|c| !of_word(c)).map_or(s.len(), |n| i + n);
        let word = &s[i..end];
        i = end;
        let plain = word
            .trim_start_matches("_xlfn.")
            .trim_start_matches("_xlws.");
        if plain == "ANCHORARRAY" || plain == "SINGLE" && word != plain {
            let (l, end) = arguments(s, i + 1);
            let inner = shown(&s[l[0].0..l[l.len() - 1].1]).into_owned();
            o += &if plain == "SINGLE" {
                format!("@{inner}")
            } else {
                format!("{inner}#")
            };
            i = end;
        } else if is_new(plain) || matches!(plain, "SORT" | "FILTER") {
            o += plain;
        } else if let Some(n) = word.strip_prefix("_xlop.") {
            o += &format!("[{n}]");
        } else {
            o += word
                .trim_start_matches("_xlpm.")
                .trim_start_matches("_xleta.");
        }
    }
    o.into()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn as_excel_writes_them() {
        // What Excel 16 build 20625 put in a file for each of these.
        for (a, b) in [
            (
                "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(5)",
                "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(5)",
            ),
            ("BYROW(A1:B4,SUM)", "_xlfn.BYROW(A1:B4,_xleta.SUM)"),
            (
                "LET(f,LAMBDA(a,a^2),f(5))",
                "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.a,_xlpm.a^2),_xlpm.f(5))",
            ),
            ("SORT(A1:A3)", "_xlfn._xlws.SORT(A1:A3)"),
            ("SUM(C1#)", "SUM(_xlfn.ANCHORARRAY(C1))"),
            ("LET(x,2,x+1)", "_xlfn.LET(_xlpm.x,2,_xlpm.x+1)"),
            (
                "'My sheet'!$C$1#&\"SORT(#1)\"",
                "_xlfn.ANCHORARRAY('My sheet'!$C$1)&\"SORT(#1)\"",
            ),
            (
                "Table1[[#Headers],[x]]&LEN(x)",
                "Table1[[#Headers],[x]]&LEN(x)",
            ),
            ("NETWORKDAYS.INTL(A1,A2)", "NETWORKDAYS.INTL(A1,A2)"),
        ] {
            assert_eq!(stored(a, true), b);
            assert_eq!(shown(b), a);
            assert_eq!(stored(b, true), b);
        }
        assert_eq!(stored("@A1:A3+1", false), "A1:A3+1");
        assert_eq!(stored("@A1:A3+1", true), "_xlfn.SINGLE(A1:A3)+1");
    }
}
