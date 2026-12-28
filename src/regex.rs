//! Regular expressions as VBScript.RegExp has them.

enum Re {
    Char(char),
    Any,
    Set(Vec<(char, char)>, bool),
    Start,
    End,
    Edge(bool),
    Back(usize),
    /// What is inside, its number if it is kept.
    Group(Vec<Vec<Re>>, Option<usize>),
    Look(Vec<Vec<Re>>, bool),
    Many(Box<Re>, usize, usize, bool),
}
pub struct Program {
    alt: Vec<Vec<Re>>,
    pub groups: usize,
    fold: bool,
    lines: bool,
}
type Caps = Vec<Option<(usize, usize)>>;

struct P<'a> {
    c: &'a [char],
    i: usize,
    groups: usize,
}
impl P<'_> {
    fn alt(&mut self) -> Option<Vec<Vec<Re>>> {
        let mut o = vec![vec![]];
        while let Some(&c) = self.c.get(self.i) {
            if c == ')' {
                break;
            }
            self.i += 1;
            if c == '|' {
                o.push(vec![]);
                continue;
            }
            let mut r = match c {
                '.' => Re::Any,
                '^' => Re::Start,
                '$' => Re::End,
                '(' => {
                    let mut kind = 'g';
                    if self.c.get(self.i) == Some(&'?') {
                        kind = *self.c.get(self.i + 1)?;
                        self.i += 2;
                    }
                    let n = self.groups + 1;
                    if kind == 'g' {
                        self.groups = n;
                    }
                    let a = self.alt()?;
                    if self.c.get(self.i) != Some(&')') {
                        return None;
                    }
                    self.i += 1;
                    match kind { 'g' => Re::Group(a, Some(n)), ':' => Re::Group(a, None), '=' => Re::Look(a, true), '!' => Re::Look(a, false), _ => return None }
                }
                '[' => {
                    let no = self.c.get(self.i) == Some(&'^');
                    self.i += no as usize;
                    let mut l = vec![];
                    loop {
                        let c = *self.c.get(self.i)?;
                        self.i += 1;
                        if c == ']' {
                            break;
                        }
                        let one = |p: &mut Self, c: char| -> Option<Re> { if c == '\\' { p.escape(true) } else { Some(Re::Char(c)) } };
                        match one(self, c)? {
                            Re::Set(s, false) => l.extend(s),
                            Re::Set(s, true) => {
                                let mut s = s;
                                s.sort();
                                let mut from = '\0';
                                for (a, b) in s {
                                    if a > from {
                                        l.push((from, char::from_u32(a as u32 - 1)?));
                                    }
                                    from = char::from_u32(b as u32 + 1)?;
                                }
                                l.push((from, char::MAX));
                            }
                            Re::Char(a) => {
                                if self.c.get(self.i) == Some(&'-') && self.c.get(self.i + 1).is_some_and(|c| *c != ']') {
                                    let c = self.c[self.i + 1];
                                    self.i += 2;
                                    let Re::Char(b) = one(self, c)? else { return None };
                                    l.push((a, b));
                                } else {
                                    l.push((a, a));
                                }
                            }
                            _ => return None,
                        }
                    }
                    Re::Set(l, no)
                }
                '\\' => self.escape(false)?,
                '*' | '+' | '?' => return None,
                c => Re::Char(c),
            };
            loop {
                let (lo, hi) = match self.c.get(self.i) {
                    Some('*') => (0, usize::MAX),
                    Some('+') => (1, usize::MAX),
                    Some('?') => (0, 1),
                    Some('{') => {
                        let Some(n) = self.c[self.i..].iter().position(|c| *c == '}') else { break };
                        let t: String = self.c[self.i + 1..self.i + n].iter().collect();
                        let (a, b) = t.split_once(',').map_or((&t[..], None), |(a, b)| (a, Some(b)));
                        let Ok(lo) = a.parse::<usize>() else { break };
                        let hi = match b { None => lo, Some("") => usize::MAX, Some(b) => b.parse().ok()? };
                        self.i += n;
                        (lo, hi)
                    }
                    _ => break,
                };
                self.i += 1;
                let lazy = self.c.get(self.i) == Some(&'?');
                self.i += lazy as usize;
                r = Re::Many(Box::new(r), lo.min(100_000), hi, !lazy);
            }
            o.last_mut()?.push(r);
        }
        Some(o)
    }
    fn escape(&mut self, set: bool) -> Option<Re> {
        let c = *self.c.get(self.i)?;
        self.i += 1;
        let word = vec![('0', '9'), ('A', 'Z'), ('_', '_'), ('a', 'z')];
        let space = vec![('\t', '\r'), (' ', ' '), ('\u{A0}', '\u{A0}')];
        let mut hex = |n: usize| {
            let t: String = self.c.get(self.i..self.i + n)?.iter().collect();
            self.i += n;
            char::from_u32(u32::from_str_radix(&t, 16).ok()?)
        };
        Some(match c {
            'd' => Re::Set(vec![('0', '9')], false),
            'D' => Re::Set(vec![('0', '9')], true),
            'w' => Re::Set(word, false),
            'W' => Re::Set(word, true),
            's' => Re::Set(space, false),
            'S' => Re::Set(space, true),
            'n' => Re::Char('\n'),
            'r' => Re::Char('\r'),
            't' => Re::Char('\t'),
            'f' => Re::Char('\u{C}'),
            'v' => Re::Char('\u{B}'),
            'x' => Re::Char(hex(2)?),
            'u' => Re::Char(hex(4)?),
            'b' if set => Re::Char('\u{8}'),
            'b' => Re::Edge(true),
            'B' if !set => Re::Edge(false),
            '1'..='9' if !set => Re::Back(c as usize - 48),
            '0' => Re::Char('\0'),
            c => Re::Char(c),
        })
    }
}

impl Program {
    pub fn new(p: &str, fold: bool, lines: bool) -> Option<Program> {
        let c: Vec<char> = p.chars().collect();
        let mut q = P { c: &c, i: 0, groups: 0 };
        let alt = q.alt()?;
        (q.i == c.len()).then_some(Program { alt, groups: q.groups, fold, lines })
    }
    /// The next match from here on: where it and its groups are.
    pub fn find(&self, s: &[char], from: usize) -> Option<Caps> {
        let mut left = 5_000_000;
        for i in from..=s.len() {
            let mut caps: Caps = vec![None; self.groups + 1];
            let mut end = None;
            if self.any(&self.alt, s, i, &mut caps, &mut left, 0, &mut |j, c| {
                end = Some((j, c.clone()));
                true
            }) {
                let (j, mut c) = end?;
                c[0] = Some((i, j));
                return Some(c);
            }
            if left == 0 {
                return None;
            }
        }
        None
    }
    fn same(&self, a: char, b: char) -> bool {
        a == b || self.fold && a.to_lowercase().eq(b.to_lowercase())
    }
    #[allow(clippy::too_many_arguments)]
    fn any(&self, l: &[Vec<Re>], s: &[char], i: usize, c: &mut Caps, left: &mut u32, deep: u32, k: &mut dyn FnMut(usize, &mut Caps) -> bool) -> bool {
        l.iter().any(|q| self.seq(q, s, i, c, left, deep, k))
    }
    #[allow(clippy::too_many_arguments)]
    fn seq(&self, l: &[Re], s: &[char], i: usize, c: &mut Caps, left: &mut u32, deep: u32, k: &mut dyn FnMut(usize, &mut Caps) -> bool) -> bool {
        let Some((r, rest)) = l.split_first() else { return k(i, c) };
        *left = left.saturating_sub(1);
        if *left == 0 || deep > 4000 {
            return false;
        }
        let deep = deep + 1;
        let word = |i: usize| s.get(i).is_some_and(|c| c.is_ascii_alphanumeric() || *c == '_');
        let next = match r {
            Re::Start => i == 0 || self.lines && s[i - 1] == '\n',
            Re::End => i == s.len() || self.lines && s[i] == '\n',
            Re::Edge(y) => ((i > 0 && word(i - 1)) != word(i)) == *y,
            Re::Look(a, y) => {
                let mut t = c.clone();
                let hit = self.any(a, s, i, &mut t, left, deep, &mut |_, _| true);
                hit == *y
            }
            Re::Back(n) => {
                let (a, b) = c.get(*n).copied().flatten().unwrap_or((0, 0));
                let n = b - a;
                return i + n <= s.len() && (0..n).all(|k| self.same(s[a + k], s[i + k])) && self.seq(rest, s, i + n, c, left, deep, k);
            }
            Re::Group(a, n) => {
                let was = n.and_then(|n| c[n]);
                let hit = self.any(a, s, i, c, left, deep, &mut |j, c| {
                    let before = n.map(|n| c[n].replace((i, j)));
                    let mut l2 = 5_000_000;
                    if self.seq(rest, s, j, c, &mut l2, deep, k) {
                        return true;
                    }
                    if let (Some(n), Some(b)) = (*n, before) {
                        c[n] = b;
                    }
                    false
                });
                if !hit && let Some(n) = n {
                    c[*n] = was;
                }
                return hit;
            }
            Re::Many(r, lo, hi, greedy) => {
                // Single characters go in a loop, so that long texts need no depth.
                if matches!(**r, Re::Char(_) | Re::Any | Re::Set(..)) {
                    let mut n = 0;
                    while n < *hi && s.get(i + n).is_some_and(|x| self.one(r, *x)) {
                        n += 1;
                    }
                    if n < *lo {
                        return false;
                    }
                    return if *greedy { (*lo..=n).rev().any(|n| self.seq(rest, s, i + n, c, left, deep, k)) } else { (*lo..=n).any(|n| self.seq(rest, s, i + n, c, left, deep, k)) };
                }
                return self.many(r, *lo, *hi, *greedy, rest, s, i, c, left, deep, k);
            }
            r => return s.get(i).is_some_and(|x| self.one(r, *x)) && self.seq(rest, s, i + 1, c, left, deep, k),
        };
        next && self.seq(rest, s, i, c, left, deep, k)
    }
    #[allow(clippy::too_many_arguments)]
    fn many(&self, r: &Re, lo: usize, hi: usize, greedy: bool, rest: &[Re], s: &[char], i: usize, c: &mut Caps, left: &mut u32, deep: u32, k: &mut dyn FnMut(usize, &mut Caps) -> bool) -> bool {
        if deep > 4000 {
            return false;
        }
        if lo == 0 && !greedy && self.seq(rest, s, i, c, left, deep, k) {
            return true;
        }
        if hi > 0 {
            let had = c.clone();
            let more = self.seq(std::slice::from_ref(r), s, i, c, left, deep + 1, &mut |j, c| {
                let mut l2 = 1_000_000;
                (j > i || lo > 0) && self.many(r, lo.saturating_sub(1), if hi == usize::MAX { hi } else { hi - 1 }, greedy, rest, s, j, c, &mut l2, deep + 1, k)
            });
            if more {
                return true;
            }
            *c = had;
        }
        lo == 0 && greedy && self.seq(rest, s, i, c, left, deep, k)
    }
    fn one(&self, r: &Re, x: char) -> bool {
        match r {
            Re::Char(c) => self.same(*c, x),
            Re::Any => x != '\n' && x != '\r',
            Re::Set(l, no) => {
                let hit = |x: char| l.iter().any(|(a, b)| (*a..=*b).contains(&x));
                (hit(x) || self.fold && (x.to_lowercase().any(hit) || x.to_uppercase().any(hit))) != *no
            }
            _ => false,
        }
    }
}
