//! The look of cells. Fonts, fills, borders and formats stay the XML they are; a change makes a new one beside them.

use crate::xml::Node;
use std::rc::Rc;

pub struct Styles {
    root: Node,
    pub dirty: bool,
    /// Number formats of the cell styles, and what they show: 0 number, 1 date, 2 money, 3 text.
    codes: Vec<(Rc<str>, u8)>,
    theme: Vec<u32>,
}
const ORDER: &str = "numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst";
const FONT: &str = "b i strike condense extend outline shadow u vertAlign sz color name family charset scheme";
const BUILT: [(u32, &str); 28] = [
    (0, "General"), (1, "0"), (2, "0.00"), (3, "#,##0"), (4, "#,##0.00"), (5, "$#,##0_);($#,##0)"), (6, "$#,##0_);[Red]($#,##0)"), (7, "$#,##0.00_);($#,##0.00)"), (8, "$#,##0.00_);[Red]($#,##0.00)"), (9, "0%"),
    (10, "0.00%"), (11, "0.00E+00"), (12, "# ?/?"), (13, "# ??/??"), (14, "m/d/yyyy"), (15, "d-mmm-yy"), (16, "d-mmm"), (17, "mmm-yy"), (18, "h:mm AM/PM"), (19, "h:mm:ss AM/PM"),
    (20, "h:mm"), (21, "h:mm:ss"), (22, "m/d/yyyy h:mm"), (37, "#,##0_);(#,##0)"), (38, "#,##0_);[Red](#,##0)"), (39, "#,##0.00_);(#,##0.00)"), (40, "#,##0.00_);[Red](#,##0.00)"), (49, "@"),
];
const PALETTE: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF,
    0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
];
/// Between 0xRRGGBB and the 0xBBGGRR of VBA.
pub fn swap(c: u32) -> u32 {
    (c & 0xFF) << 16 | c & 0xFF00 | c >> 16 & 0xFF
}
pub fn palette(i: i32) -> Option<u32> {
    PALETTE.get((i - 1) as usize).copied()
}
pub fn palette_index(c: u32) -> i32 {
    PALETTE.iter().position(|p| *p == c).map_or_else(
        || {
            let far = |a: u32, b: u32| (0..3).map(|i| ((a >> (8 * i) & 255) as i32 - (b >> (8 * i) & 255) as i32).pow(2)).sum::<i32>();
            (0..56).min_by_key(|i| far(PALETTE[*i], c)).unwrap() as i32 + 1
        },
        |i| i as i32 + 1,
    )
}

impl Styles {
    pub fn new(xml: &str, theme: &str) -> Option<Styles> {
        let mut root = Node::parse(xml)?;
        for n in ["fonts", "fills", "borders", "cellXfs"] {
            root.need(n, ORDER);
        }
        // Everything points at the first one if it points at nothing.
        let first = |root: &mut Node, list: &str, n: Node| {
            let l = root.need(list, ORDER);
            if l.kids.is_empty() {
                l.kids.push(n);
            }
        };
        first(&mut root, "fonts", Node { name: "font".into(), kids: vec![Node::new("sz", &[("val", "11")]), Node::new("name", &[("val", "Calibri")])], ..Default::default() });
        first(&mut root, "fills", Node { name: "fill".into(), kids: vec![Node::new("patternFill", &[("patternType", "none")])], ..Default::default() });
        first(&mut root, "borders", Node::new("border", &[]));
        first(&mut root, "cellXfs", Node::new("xf", &[]));
        let mut colours = vec![];
        if let Some(t) = Node::parse(theme) {
            fn scheme(n: &Node) -> Option<&Node> {
                if n.name == "clrScheme" { Some(n) } else { n.kids.iter().find_map(scheme) }
            }
            for k in scheme(&t).map_or(&[][..], |s| &s.kids) {
                let v = k.kids.first().and_then(|c| c.get("lastClr").or(c.get("val"))).unwrap_or("0");
                colours.push(u32::from_str_radix(v, 16).unwrap_or(0));
            }
        }
        // The first four stand in another order than their numbers.
        if colours.len() >= 4 {
            colours.swap(0, 1);
            colours.swap(2, 3);
        }
        let mut s = Styles { root, dirty: false, codes: vec![], theme: colours };
        (0..s.count()).for_each(|i| s.learn(i));
        Some(s)
    }
    fn list(&self, n: &str) -> &[Node] {
        self.root.kid(n).map_or(&[], |k| &k.kids)
    }
    fn count(&self) -> usize {
        self.list("cellXfs").len()
    }
    fn learn(&mut self, i: usize) {
        let id: u32 = self.list("cellXfs")[i].get("numFmtId").and_then(|n| n.parse().ok()).unwrap_or(0);
        let own = self.list("numFmts").iter().find(|f| f.get("numFmtId").and_then(|n| n.parse().ok()) == Some(id)).and_then(|f| f.get("formatCode"));
        let code: String = match own {
            Some(c) => crate::xml::unescape(c),
            None => BUILT.iter().find(|b| b.0 == id).map_or("General", |b| b.1).into(),
        };
        let kind = if code == "General" { 0 } else if code == "@" { 3 } else if crate::format::is_date(&code) { 1 } else if code.contains(['$', '€', '£', '¥']) && !code.contains("[$-") && !code.contains('%') { 2 } else { 0 };
        self.codes.push((code.into(), kind));
    }
    pub fn code(&self, xf: u32) -> &Rc<str> {
        &self.codes.get(xf as usize).unwrap_or(&self.codes[0]).0
    }
    pub fn kind(&self, xf: u32) -> u8 {
        self.codes.get(xf as usize).map_or(0, |c| c.1)
    }
    fn xf(&self, xf: u32) -> &Node {
        let l = self.list("cellXfs");
        l.get(xf as usize).unwrap_or(&l[0])
    }
    fn of(&self, xf: u32, list: &str, id: &str) -> &Node {
        let l = self.list(list);
        let i: usize = self.xf(xf).get(id).and_then(|n| n.parse().ok()).unwrap_or(0);
        l.get(i).unwrap_or(&l[0])
    }
    pub fn font(&self, xf: u32) -> &Node {
        self.of(xf, "fonts", "fontId")
    }
    pub fn border(&self, xf: u32) -> &Node {
        self.of(xf, "borders", "borderId")
    }
    /// The colour of the fill, if there is one.
    pub fn fill(&self, xf: u32) -> Option<u32> {
        let p = self.of(xf, "fills", "fillId").kid("patternFill")?;
        if matches!(p.get("patternType"), None | Some("none")) {
            return None;
        }
        self.colour(p.kid("fgColor")).or(Some(0xFFFFFF))
    }
    pub fn align(&self, xf: u32, a: &str) -> Option<&str> {
        self.xf(xf).kid("alignment")?.get(a)
    }
    pub fn locked(&self, xf: u32) -> bool {
        self.xf(xf).kid("protection").and_then(|p| p.get("locked")).is_none_or(|v| v != "0")
    }
    /// A colour element as 0xRRGGBB.
    pub fn colour(&self, n: Option<&Node>) -> Option<u32> {
        let n = n?;
        if let Some(c) = n.get("rgb") {
            return u32::from_str_radix(c, 16).ok().map(|c| c & 0xFFFFFF);
        }
        if let Some(i) = n.get("indexed").and_then(|i| i.parse::<i32>().ok()) {
            return if i < 8 { palette(i + 1) } else { palette(i - 7) };
        }
        let c = *self.theme.get(n.get("theme")?.parse::<usize>().ok()?)?;
        let tint: f64 = n.get("tint").and_then(|t| t.parse().ok()).unwrap_or(0.0);
        let f = |v: u32| {
            let v = v as f64;
            (if tint < 0.0 { v * (1.0 + tint) } else { v + (255.0 - v) * tint }).round().clamp(0.0, 255.0) as u32
        };
        Some(f(c >> 16 & 255) << 16 | f(c >> 8 & 255) << 8 | f(c & 255))
    }

    /// Finds the node in a list or adds it.
    fn keep(&mut self, list: &str, n: Node) -> usize {
        let l = self.root.need(list, ORDER);
        if let Some(i) = l.kids.iter().position(|k| *k == n) {
            return i;
        }
        l.kids.push(n);
        let c = l.kids.len().to_string();
        l.set("count", Some(&c));
        self.dirty = true;
        l.kids.len() - 1
    }
    fn keep_xf(&mut self, n: Node) -> u32 {
        let had = self.count();
        let i = self.keep("cellXfs", n);
        if i == had {
            self.learn(i);
        }
        i as u32
    }
    fn swap(&mut self, xf: u32, list: &str, id: &str, apply: &str, n: Node) -> u32 {
        let i = self.keep(list, n);
        let mut x = self.xf(xf).clone();
        x.set(id, Some(&i.to_string()));
        x.set(apply, Some("1"));
        self.keep_xf(x)
    }
    /// Sets a part of the font, such as b or sz, or takes it away.
    pub fn set_font(&mut self, xf: u32, part: &str, a: Option<&[(&str, &str)]>) -> u32 {
        let mut f = self.font(xf).clone();
        f.drop_kid(part);
        if let Some(a) = a {
            *f.need(part, FONT) = Node::new(part, a);
        }
        if part == "name" {
            f.drop_kid("scheme");
        }
        self.swap(xf, "fonts", "fontId", "applyFont", f)
    }
    pub fn set_fill(&mut self, xf: u32, colour: Option<u32>) -> u32 {
        let mut p = Node::new("patternFill", &[("patternType", if colour.is_some() { "solid" } else { "none" })]);
        if let Some(c) = colour {
            p.kids = vec![Node::new("fgColor", &[("rgb", &format!("FF{c:06X}"))]), Node::new("bgColor", &[("indexed", "64")])];
        }
        self.swap(xf, "fills", "fillId", "applyFill", Node { name: "fill".into(), kids: vec![p], ..Default::default() })
    }
    /// One side: left, right, top, bottom or diagonal. None keeps what it had.
    pub fn set_border(&mut self, xf: u32, side: &str, style: Option<&str>, colour: Option<u32>) -> u32 {
        const SIDES: &str = "left right top bottom diagonal";
        let mut b = self.border(xf).clone();
        for s in SIDES.split(' ') {
            b.need(s, SIDES);
        }
        let k = b.need(side, SIDES);
        if let Some(s) = style {
            k.set("style", if s == "none" { None } else { Some(s) });
            if s == "none" {
                k.kids.clear();
            } else if k.kids.is_empty() {
                k.kids.push(Node::new("color", &[("auto", "1")]));
            }
        }
        if let Some(c) = colour {
            if k.get("style").is_none() {
                k.set("style", Some("thin"));
            }
            k.kids = vec![Node::new("color", &[("rgb", &format!("FF{c:06X}"))])];
        }
        self.swap(xf, "borders", "borderId", "applyBorder", b)
    }
    pub fn set_code(&mut self, xf: u32, code: &str) -> u32 {
        if **self.code(xf) == *code {
            return xf;
        }
        let built = BUILT.iter().find(|b| b.1.eq_ignore_ascii_case(code)).map(|b| b.0);
        let id = built.unwrap_or_else(|| {
            let esc = crate::xml::escape(code);
            let l = self.list("numFmts");
            let num = |n: &Node| n.get("numFmtId").and_then(|n| n.parse::<u32>().ok()).unwrap_or(0);
            if let Some(n) = l.iter().find(|f| f.get("formatCode") == Some(&esc)) {
                return num(n);
            }
            let id = l.iter().map(num).max().unwrap_or(0).max(163) + 1;
            self.keep("numFmts", Node::new("numFmt", &[("numFmtId", &id.to_string()), ("formatCode", &esc)]));
            id
        });
        let mut x = self.xf(xf).clone();
        x.set("numFmtId", Some(&id.to_string()));
        x.set("applyNumberFormat", Some("1"));
        self.keep_xf(x)
    }
    pub fn set_align(&mut self, xf: u32, a: &str, v: Option<&str>) -> u32 {
        let mut x = self.xf(xf).clone();
        x.need("alignment", "alignment protection").set(a, v);
        if x.kid("alignment").is_some_and(|k| k.attrs.is_empty()) {
            x.drop_kid("alignment");
        }
        x.set("applyAlignment", Some("1"));
        self.keep_xf(x)
    }
    pub fn set_locked(&mut self, xf: u32, on: bool) -> u32 {
        let mut x = self.xf(xf).clone();
        x.need("protection", "alignment protection").set("locked", Some(if on { "1" } else { "0" }));
        x.set("applyProtection", Some("1"));
        self.keep_xf(x)
    }
    /// Takes a style of another workbook over.
    pub fn import(&mut self, from: &Styles, xf: u32) -> u32 {
        let mut x = self.list("cellXfs")[0].clone();
        for (list, id) in [("fonts", "fontId"), ("fills", "fillId"), ("borders", "borderId")] {
            let i = self.keep(list, from.of(xf, list, id).clone());
            x.set(id, Some(&i.to_string()));
        }
        x.kids = from.xf(xf).kids.clone();
        let n = self.keep_xf(x);
        self.set_code(n, &from.code(xf).clone())
    }
    pub fn xml(&self) -> String {
        let mut r = self.root.clone();
        r.set("xmlns", Some("http://schemas.openxmlformats.org/spreadsheetml/2006/main"));
        let mut o = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
        r.write(&mut o);
        o
    }
}
