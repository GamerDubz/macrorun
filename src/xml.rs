//! Just enough XML for Office files: a reader over text, and small trees that can be changed and written back.

pub enum Ev<'a> {
    /// Name without its prefix, attributes, closed at once.
    Open(&'a str, &'a str, bool),
    Close(&'a str),
    Text(&'a str),
}
pub struct Xml<'a> {
    pub s: &'a str,
    pub at: usize,
}
pub fn read(s: &str) -> Xml<'_> {
    Xml { s, at: 0 }
}
fn local(n: &str) -> &str {
    n.rsplit(':').next().unwrap()
}
impl<'a> Iterator for Xml<'a> {
    type Item = Ev<'a>;
    fn next(&mut self) -> Option<Ev<'a>> {
        loop {
            let r = &self.s[self.at..];
            if r.is_empty() {
                return None;
            }
            if !r.starts_with('<') {
                let n = r.find('<').unwrap_or(r.len());
                self.at += n;
                return Some(Ev::Text(&r[..n]));
            }
            if let Some(c) = r.strip_prefix("<![CDATA[") {
                let n = c.find("]]>").unwrap_or(c.len());
                self.at += (9 + n + 3).min(r.len());
                return Some(Ev::Text(&c[..n]));
            }
            if r.starts_with("<!--") {
                self.at += r.find("-->").map_or(r.len(), |n| n + 3);
                continue;
            }
            let mut quote = None;
            let close = r.bytes().enumerate().skip(1).find_map(|(index, byte)| {
                match quote {
                    Some(delimiter) if byte == delimiter => quote = None,
                    None if matches!(byte, b'"' | b'\'') => quote = Some(byte),
                    None if byte == b'>' => return Some(index),
                    _ => {}
                }
                None
            });
            let Some(n) = close else {
                self.at = self.s.len();
                return None;
            };
            self.at += n + 1;
            let t = &r[1..n];
            if t.starts_with(['?', '!']) {
                continue;
            }
            if let Some(n) = t.strip_prefix('/') {
                return Some(Ev::Close(local(n.trim())));
            }
            let (t, end) = t.strip_suffix('/').map_or((t, false), |t| (t, true));
            let n = t.find(|c: char| c.is_ascii_whitespace()).unwrap_or(t.len());
            return Some(Ev::Open(local(&t[..n]), &t[n..], end));
        }
    }
}
impl<'a> Xml<'a> {
    /// Goes on to the end of the element that was just opened.
    pub fn skip_element(&mut self) {
        let mut deep = 1;
        for e in self.by_ref() {
            match e {
                Ev::Open(_, _, false) => deep += 1,
                Ev::Close(_) => deep -= 1,
                _ => {}
            }
            if deep == 0 {
                break;
            }
        }
    }
}

/// All attributes, still escaped.
pub fn attrs(mut a: &str) -> impl Iterator<Item = (&str, &str)> {
    std::iter::from_fn(move || {
        let eq = a.find('=')?;
        let name = a[..eq].trim();
        let rest = a[eq + 1..].trim_start();
        let q = rest.chars().next().filter(|c| matches!(c, '"' | '\''))?;
        let end = rest[1..].find(q)? + 1;
        a = &rest[end + 1..];
        Some((name, &rest[1..end]))
    })
}
pub fn attr<'a>(a: &'a str, name: &str) -> Option<&'a str> {
    attrs(a).find(|(n, _)| *n == name).map(|a| a.1)
}

pub fn unescape(s: &str) -> String {
    if !s.contains('&') {
        return s.replace("\r\n", "\n");
    }
    let mut o = String::with_capacity(s.len());
    let mut r = s;
    while let Some(i) = r.find('&') {
        o += &r[..i];
        r = &r[i..];
        let end = r.find(';').filter(|n| *n < 12);
        let c = end.and_then(|n| match &r[1..n] {
            "amp" => Some('&'),
            "lt" => Some('<'),
            "gt" => Some('>'),
            "quot" => Some('"'),
            "apos" => Some('\''),
            h if h.starts_with("#x") => char::from_u32(u32::from_str_radix(&h[2..], 16).ok()?),
            d if d.starts_with('#') => char::from_u32(d[1..].parse().ok()?),
            _ => None,
        });
        match c {
            Some(c) => {
                o.push(c);
                r = &r[end.unwrap() + 1..];
            }
            None => {
                o.push('&');
                r = &r[1..];
            }
        }
    }
    o + r
}
pub fn escape(s: &str) -> String {
    let mut o = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => o += "&amp;",
            '<' => o += "&lt;",
            '>' => o += "&gt;",
            '"' => o += "&quot;",
            '\t' | '\n' => o.push(c),
            '\r' => o += "&#13;",
            // Not allowed in XML at all; Office writes them like this.
            c if (c as u32) < 32 || c as u32 == 0xFFFE || c as u32 == 0xFFFF => o += &format!("_x{:04X}_", c as u32),
            c => o.push(c),
        }
    }
    o
}

/// An element with what is in it. Names and attributes stay as they were written.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct Node {
    pub name: String,
    pub attrs: Vec<(String, String)>,
    pub kids: Vec<Node>,
    pub text: String,
}
impl Node {
    pub fn new(name: &str, a: &[(&str, &str)]) -> Node {
        Node { name: name.into(), attrs: a.iter().map(|a| (a.0.into(), a.1.into())).collect(), ..Default::default() }
    }
    pub fn parse(s: &str) -> Option<Node> {
        let mut stack: Vec<Node> = vec![Node::default()];
        for e in read(s) {
            match e {
                Ev::Open(n, a, end) => {
                    let node = Node { name: n.into(), attrs: attrs(a).map(|(n, v)| (n.into(), v.into())).collect(), ..Default::default() };
                    if end { stack.last_mut()?.kids.push(node) } else { stack.push(node) }
                    if stack.len() > 200 {
                        return None;
                    }
                }
                Ev::Close(_) => {
                    let n = stack.pop()?;
                    stack.last_mut()?.kids.push(n);
                }
                Ev::Text(t) => {
                    let n = stack.last_mut()?;
                    if n.kids.is_empty() && !(t.trim().is_empty() && n.name != "t") {
                        n.text += t;
                    }
                }
            }
        }
        stack.into_iter().next()?.kids.into_iter().next()
    }
    pub fn get(&self, a: &str) -> Option<&str> {
        self.attrs.iter().find(|x| x.0 == a).map(|x| &x.1[..])
    }
    pub fn set(&mut self, a: &str, v: Option<&str>) {
        match (self.attrs.iter().position(|x| x.0 == a), v) {
            (Some(i), Some(v)) => self.attrs[i].1 = v.into(),
            (Some(i), None) => drop(self.attrs.remove(i)),
            (None, Some(v)) => self.attrs.push((a.into(), v.into())),
            _ => {}
        }
    }
    pub fn kid(&self, n: &str) -> Option<&Node> {
        self.kids.iter().find(|k| k.name == n)
    }
    /// The child of this name, made in its place if it is not there. `order` lists the names as the format wants them.
    pub fn need(&mut self, n: &str, order: &str) -> &mut Node {
        let i = match self.kids.iter().position(|k| k.name == n) {
            Some(i) => i,
            None => {
                let place = |n: &str| order.split(' ').position(|o| o == n).unwrap_or(usize::MAX);
                let me = place(n);
                let i = self.kids.iter().position(|k| place(&k.name) > me).unwrap_or(self.kids.len());
                self.kids.insert(i, Node::new(n, &[]));
                i
            }
        };
        &mut self.kids[i]
    }
    pub fn drop_kid(&mut self, n: &str) {
        self.kids.retain(|k| k.name != n);
    }
    pub fn write(&self, o: &mut String) {
        *o += "<";
        *o += &self.name;
        for (n, v) in &self.attrs {
            *o += &format!(" {n}=\"{v}\"");
        }
        if self.kids.is_empty() && self.text.is_empty() {
            *o += "/>";
            return;
        }
        *o += ">";
        *o += &self.text;
        self.kids.iter().for_each(|k| k.write(o));
        *o += &format!("</{}>", self.name);
    }
}
