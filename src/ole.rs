//! The macro project of a workbook, `vbaProject.bin`: a compound file with packed source code. Reads it and makes new ones.

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Kind {
    Module,
    Class,
    /// ThisWorkbook or a sheet.
    Document,
    Form,
}
#[derive(Clone, Debug)]
pub struct Module {
    pub name: String,
    pub kind: Kind,
    pub code: String,
}

fn n16(b: &[u8], i: usize) -> Option<usize> {
    Some(u16::from_le_bytes(b.get(i..i.checked_add(2)?)?.try_into().ok()?) as usize)
}
fn n32(b: &[u8], i: usize) -> Option<usize> {
    Some(u32::from_le_bytes(b.get(i..i.checked_add(4)?)?.try_into().ok()?) as usize)
}

/// The streams of a compound file, with their paths.
fn streams(b: &[u8]) -> Option<Vec<(String, Vec<u8>)>> {
    if !b.starts_with(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) {
        return None;
    }
    let sector_bits = n16(b, 30)?;
    if !matches!(sector_bits, 9 | 12) || n16(b, 32)? != 6 {
        return None;
    }
    let (big, small) = (1usize << sector_bits, 64);
    let most = b.len() / big + 1;
    let sector = |i: usize| b.get(i.checked_add(1)?.checked_mul(big)?..).map(|s| &s[..s.len().min(big)]);
    // Where the parts of the table are: 109 in the header, more in a chain.
    let mut parts: Vec<usize> = (0..109).filter_map(|i| n32(b, 76 + i * 4)).filter(|v| *v < 0xFFFF_FFF0).collect();
    let mut next = n32(b, 68)?;
    let extra_sectors = n32(b, 72)?.min(most);
    for _ in 0..extra_sectors {
        if next >= 0xFFFF_FFF0 || parts.len() >= most {
            break;
        }
        let s = sector(next)?;
        parts.extend((0..big / 4 - 1).filter_map(|i| n32(s, i * 4)).filter(|v| *v < 0xFFFF_FFF0));
        next = n32(s, big - 4)?;
    }
    let mut fat = vec![];
    for p in parts.into_iter().take(most) {
        fat.extend(sector(p)?.as_chunks::<4>().0.iter().map(|c| u32::from_le_bytes(*c) as usize));
    }
    let chain = |mut i: usize, size: usize| {
        let mut o = vec![];
        while i < 0xFFFF_FFF0 && o.len() < size && o.len() <= b.len() {
            o.extend(sector(i)?);
            i = *fat.get(i)?;
        }
        o.truncate(size);
        Some(o)
    };
    let dir = chain(n32(b, 48)?, usize::MAX)?;
    let short: Vec<usize> = chain(n32(b, 60)?, usize::MAX)?.as_chunks::<4>().0.iter().map(|c| u32::from_le_bytes(*c) as usize).collect();
    let store = chain(n32(&dir, 116)?, n32(&dir, 120)?)?;
    let cut = n32(b, 56)?;
    let mut o = vec![];
    let mut todo = vec![(n32(&dir, 76)?, String::new())];
    let mut left = dir.len() / 128 + 1;
    while let Some((i, up)) = todo.pop() {
        if i >= dir.len() / 128 || left == 0 {
            continue;
        }
        left -= 1;
        let e = &dir[i * 128..][..128];
        let len = n16(e, 64)?.clamp(2, 64) / 2 - 1;
        let name = up.clone() + &String::from_utf16_lossy(&(0..len).map(|k| n16(e, k * 2).unwrap() as u16).collect::<Vec<_>>());
        todo.push((n32(e, 68)?, up.clone()));
        todo.push((n32(e, 72)?, up));
        let (from, size) = (n32(e, 116)?, n32(e, 120)?);
        match e[66] {
            1 => todo.push((n32(e, 76)?, name + "/")),
            2 if size >= cut => o.push((name, chain(from, size)?)),
            2 => {
                let (mut at, mut d) = (from, vec![]);
                while d.len() < size && at < 0xFFFF_FFF0 {
                    d.extend(store.get(at.checked_mul(small)?..)?.iter().take(small));
                    at = *short.get(at)?;
                }
                d.truncate(size);
                o.push((name, d));
            }
            _ => {}
        }
    }
    Some(o)
}

/// Unpacks what [MS-OVBA] 2.4.1 describes.
fn unpack(b: &[u8]) -> Option<Vec<u8>> {
    if b.first() != Some(&1) {
        return None;
    }
    let (mut o, mut at) = (vec![], 1);
    while let Some(head) = n16(b, at) {
        let end = (at + 3 + (head & 0xFFF)).min(b.len());
        at += 2;
        let first = o.len();
        if head & 0x8000 == 0 {
            o.extend(b.get(at..(at + 4096).min(b.len()))?);
            at += 4096;
            continue;
        }
        while at < end {
            let flags = b[at];
            at += 1;
            for bit in 0..8 {
                if at >= end {
                    break;
                }
                if flags >> bit & 1 == 0 {
                    o.push(b[at]);
                    at += 1;
                    continue;
                }
                let t = n16(b, at)?;
                at += 2;
                let far = usize::BITS - (o.len() - first).saturating_sub(1).leading_zeros();
                let bits = 16 - far.max(4);
                let (len, back) = ((t & ((1 << bits) - 1)) + 3, (t >> bits) + 1);
                let from = o.len().checked_sub(back)?;
                for i in from..from + len {
                    o.push(o[i]);
                }
            }
        }
        at = end;
    }
    Some(o)
}
/// Packs as [MS-OVBA] 2.4.1 describes. Excel does not load a module with chunks that are left as they are.
fn pack(b: &[u8]) -> Vec<u8> {
    let mut o = vec![1];
    for c in b.chunks(4096) {
        let d = squeeze(c);
        if d.len() <= 4096 {
            o.extend((0xB000 | (d.len() - 1) as u16).to_le_bytes());
            o.extend(d);
        } else {
            // See `packs`.
            let mut full = c.to_vec();
            full.resize(4096, b' ');
            o.extend(0x3FFFu16.to_le_bytes());
            o.extend(full);
        }
    }
    o
}
fn squeeze(c: &[u8]) -> Vec<u8> {
    let (mut o, mut at) = (vec![], 0);
    // Where the same three bytes were before: the last place, and from there the one before it.
    let mut last = std::collections::HashMap::<&[u8], usize>::new();
    let mut before = vec![usize::MAX; c.len()];
    while at < c.len() {
        let flags = o.len();
        o.push(0);
        for bit in 0..8 {
            if at >= c.len() {
                break;
            }
            let bits = 16 - (usize::BITS - at.saturating_sub(1).leading_zeros()).max(4);
            let most = ((1usize << bits) + 2).min(c.len() - at);
            let (mut best, mut from) = ((0, 0), c.get(at..at + 3).and_then(|k| last.get(k)).copied().unwrap_or(usize::MAX));
            for _ in 0..64 {
                if from == usize::MAX {
                    break;
                }
                let n = (0..most).take_while(|i| c[from + i] == c[at + i]).count();
                if n > best.0 {
                    best = (n, at - from);
                }
                from = before[from];
            }
            let n = if best.0 >= 3 {
                o[flags] |= 1 << bit;
                o.extend((((best.1 - 1) << bits | (best.0 - 3)) as u16).to_le_bytes());
                best.0
            } else {
                o.push(c[at]);
                1
            };
            for (i, before) in before.iter_mut().enumerate().skip(at).take(n) {
                if let Some(k) = c.get(i..i + 3) {
                    *before = last.insert(k, i).unwrap_or(usize::MAX);
                }
            }
            at += n;
        }
    }
    o
}

const HIGH: [char; 32] = [
    '€', '\u{81}', '‚', 'ƒ', '„', '…', '†', '‡', 'ˆ', '‰', 'Š', '‹', 'Œ', '\u{8D}', 'Ž', '\u{8F}', '\u{90}', '‘', '’', '“', '”', '•', '–', '—', '˜', '™', 'š', '›', 'œ', '\u{9D}', 'ž', 'Ÿ',
];
/// Windows Western, or UTF-8 where the project says so.
fn letters(b: &[u8], page: usize) -> String {
    if page == 65001 {
        return String::from_utf8_lossy(b).into();
    }
    b.iter().map(|&c| if (0x80..0xA0).contains(&c) { HIGH[c as usize - 0x80] } else { c as char }).collect()
}
fn bytes(s: &str) -> Vec<u8> {
    s.chars().map(|c| HIGH.iter().position(|h| *h == c).map_or(if (c as u32) < 256 { c as u8 } else { b'?' }, |i| i as u8 + 0x80)).collect()
}

/// The modules in a `vbaProject.bin`, in their order.
pub fn modules(b: &[u8]) -> Option<Vec<Module>> {
    let files = streams(b)?;
    let get = |n: &str| files.iter().find(|f| f.0.eq_ignore_ascii_case(n)).map(|f| &f.1);
    let dir = unpack(get("VBA/dir")?)?;
    let project = get("PROJECT").map(|p| letters(p, 1252)).unwrap_or_default();
    let (mut o, mut at, mut page) = (vec![], 0, 1252);
    let (mut name, mut stream, mut from) = (String::new(), String::new(), 0);
    while let (Some(id), Some(mut size)) = (n16(&dir, at), n32(&dir, at + 2)) {
        // The version record says 4 and holds 6.
        if id == 9 {
            size = 6;
        }
        let d = dir.get(at + 6..at.checked_add(6 + size)?)?;
        at += 6 + size;
        match id {
            0x03 => page = n16(d, 0)?,
            0x19 => name = letters(d, page),
            0x1A => stream = letters(d, page),
            0x31 => from = n32(d, 0)?,
            0x2B => {
                let raw = get(&format!("VBA/{stream}")).and_then(|s| unpack(s.get(from..)?))?;
                let code = letters(&raw, page);
                let named = |k: &str| project.lines().any(|l| l.strip_prefix(k).is_some_and(|r| r.split('/').next().unwrap().eq_ignore_ascii_case(&name)));
                let kind = if named("Document=") {
                    Kind::Document
                } else if named("BaseClass=") {
                    Kind::Form
                } else if named("Class=") {
                    Kind::Class
                } else {
                    Kind::Module
                };
                o.push(Module { name: std::mem::take(&mut name), kind, code });
            }
            _ => {}
        }
    }
    Some(o)
}

/// Is the project locked for viewing, and does it have a password?
pub fn guard(b: &[u8]) -> Option<(bool, bool)> {
    let files = streams(b)?;
    let text = letters(
        &files
            .iter()
            .find(|f| f.0.eq_ignore_ascii_case("PROJECT"))?
            .1,
        1252,
    );
    // The project text hides these few bytes by a simple running sum.
    let open = |key: &str| -> Option<Vec<u8>> {
        let hex = text
            .lines()
            .find_map(|l| l.strip_prefix(key)?.strip_prefix("=\"")?.strip_suffix('"'))?;
        let b: Vec<u8> = (0..hex.len() / 2)
            .filter_map(|i| u8::from_str_radix(hex.get(2 * i..2 * i + 2)?, 16).ok())
            .collect();
        let (seed, version, key) = (*b.first()?, *b.get(1)?, *b.get(2)?);
        let (mut before, mut last, mut plain) = (version, key, seed ^ key);
        let mut o = vec![];
        for c in &b[3..] {
            let x = c ^ before.wrapping_add(plain);
            (before, last, plain) = (last, *c, x);
            o.push(x);
        }
        let from = (seed & 6) as usize / 2;
        let size = n32(&o, from)?;
        (seed ^ version == 2).then_some(o.get(from + 4..(from + 4).checked_add(size)?)?.to_vec())
    };
    Some((open("CMG")?.iter().any(|x| *x != 0), open("DPB")? != [0]))
}

/// The text of a module with the attributes that Excel wants.
fn source(m: &Module) -> Vec<u8> {
    let has = |k: &str| m.code.contains(k);
    let mut code = String::new();
    if !has("Attribute VB_Name") {
        code += &format!("Attribute VB_Name = \"{}\"\r\n", m.name);
        if m.kind == Kind::Document {
            let id = if m.name == "ThisWorkbook" { "00020819" } else { "00020820" };
            code += &format!("Attribute VB_Base = \"0{{{id}-0000-0000-C000-000000000046}}\"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = True\r\nAttribute VB_TemplateDerived = False\r\nAttribute VB_Customizable = True\r\n");
        } else if m.kind == Kind::Class {
            code += "Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n";
        }
    }
    code += &m.code.replace("\r\n", "\n").replace('\n', "\r\n");
    bytes(&code)
}
/// Whether Excel can load the module after packing. Only long random text does not get smaller, and Excel refuses it as it is.
pub fn packs(m: &Module) -> bool {
    source(m).chunks(4096).all(|c| squeeze(c).len() <= 4096)
}

/// Makes a `vbaProject.bin` that Excel opens. Documents must be there for the workbook and each sheet.
pub fn project(mods: &[Module]) -> Vec<u8> {
    let mut dir = vec![];
    let rec = |id: u16, d: &[u8], o: &mut Vec<u8>| {
        o.extend(id.to_le_bytes());
        o.extend((d.len() as u32).to_le_bytes());
        o.extend(d);
    };
    let wide = |s: &str| s.encode_utf16().flat_map(|c| c.to_le_bytes()).collect::<Vec<_>>();
    rec(1, &1u32.to_le_bytes(), &mut dir);
    rec(2, &0x409u32.to_le_bytes(), &mut dir);
    rec(0x14, &0x409u32.to_le_bytes(), &mut dir);
    rec(3, &1252u16.to_le_bytes(), &mut dir);
    rec(4, b"VBAProject", &mut dir);
    for id in [5, 0x40, 6, 0x3D] {
        rec(id, &[], &mut dir);
    }
    rec(7, &0u32.to_le_bytes(), &mut dir);
    rec(8, &0u32.to_le_bytes(), &mut dir);
    dir.extend([9, 0, 4, 0, 0, 0, 1, 0, 0, 0, 1, 0]);
    rec(0x0C, &[], &mut dir);
    rec(0x3C, &[], &mut dir);
    for (n, lib) in [
        ("stdole", "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation"),
        ("Office", "*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library"),
    ] {
        rec(0x16, n.as_bytes(), &mut dir);
        rec(0x3E, &wide(n), &mut dir);
        let mut d = (lib.len() as u32).to_le_bytes().to_vec();
        d.extend(lib.as_bytes());
        d.extend([0; 6]);
        rec(0x0D, &d, &mut dir);
    }
    rec(0x0F, &(mods.len() as u16).to_le_bytes(), &mut dir);
    rec(0x13, &0xFFFFu16.to_le_bytes(), &mut dir);
    let mut files = vec![];
    let mut text = String::from("ID=\"{917DED54-440B-4FD1-A5C1-74ACF261E600}\"\r\n");
    let mut names = vec![];
    for m in mods {
        let n = bytes(&m.name);
        rec(0x19, &n, &mut dir);
        rec(0x47, &wide(&m.name), &mut dir);
        rec(0x1A, &n, &mut dir);
        rec(0x32, &wide(&m.name), &mut dir);
        rec(0x1C, &[], &mut dir);
        rec(0x48, &[], &mut dir);
        rec(0x31, &0u32.to_le_bytes(), &mut dir);
        rec(0x1E, &0u32.to_le_bytes(), &mut dir);
        rec(0x2C, &0xFFFFu16.to_le_bytes(), &mut dir);
        rec(if m.kind == Kind::Module { 0x21 } else { 0x22 }, &[], &mut dir);
        rec(0x2B, &[], &mut dir);
        text += &match m.kind {
            Kind::Document => format!("Document={}/&H00000000\r\n", m.name),
            Kind::Module => format!("Module={}\r\n", m.name),
            _ => format!("Class={}\r\n", m.name),
        };
        names.extend(&n);
        names.push(0);
        names.extend(wide(&m.name));
        names.extend([0, 0]);
        files.push((format!("VBA/{}", m.name), pack(&source(m))));
    }
    names.extend([0, 0]);
    dir.extend([0x10, 0, 0, 0, 0, 0]);
    text += "Name=\"VBAProject\"\r\nHelpContextID=\"0\"\r\nVersionCompatible32=\"393222000\"\r\nCMG=\"0705D8E3D8EDDBF1DBF1DBF1DBF1\"\r\nDPB=\"0E0CD1ECDFF4E7F5E7F5E7\"\r\nGC=\"1517CAF1D6F9D7F9D706\"\r\n\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\n";
    for m in mods {
        text += &format!("{}=0, 0, 0, 0, C\r\n", m.name);
    }
    files.push(("VBA/_VBA_PROJECT".into(), vec![0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0]));
    files.push(("VBA/dir".into(), pack(&dir)));
    files.push(("PROJECT".into(), bytes(&text)));
    files.push(("PROJECTwm".into(), names));
    compound(files)
}

/// A compound file with one folder, `VBA`.
fn compound(files: Vec<(String, Vec<u8>)>) -> Vec<u8> {
    const END: u32 = 0xFFFF_FFFE;
    const FREE: u32 = 0xFFFF_FFFF;
    // Entry 0 is the root and 1 the folder; names are sorted by length, then by letter, each list balanced as a tree.
    let mut list: Vec<(String, u8, bool, Vec<u8>)> = vec![("Root Entry".into(), 5, false, vec![]), ("VBA".into(), 1, false, vec![])];
    for (n, d) in files {
        match n.strip_prefix("VBA/") {
            Some(n) => list.push((n.into(), 2, true, d)),
            None => list.push((n, 2, false, d)),
        }
    }
    let mut links = vec![[FREE; 3]; list.len()];
    fn tree(s: &[usize], links: &mut [[u32; 3]]) -> u32 {
        if s.is_empty() {
            return FREE;
        }
        let m = s.len() / 2;
        let (l, r) = (tree(&s[..m], links), tree(&s[m + 1..], links));
        (links[s[m]][0], links[s[m]][1]) = (l, r);
        s[m] as u32
    }
    for (up, inside) in [(0, false), (1, true)] {
        let mut s: Vec<usize> = (1..list.len()).filter(|&i| list[i].2 == inside).collect();
        s.sort_by_key(|&i| (list[i].0.encode_utf16().count(), list[i].0.to_uppercase()));
        links[up][2] = tree(&s, &mut links);
    }
    let (mut small, mut short, mut fat, mut body, mut place) = (vec![], vec![], vec![], vec![], vec![(END, 0u32); list.len()]);
    let add = |d: &[u8], fat: &mut Vec<u32>, body: &mut Vec<u8>| {
        let (first, n) = (fat.len() as u32, d.len().div_ceil(512) as u32);
        if n == 0 {
            return END;
        }
        fat.extend((1..=n).map(|i| if i == n { END } else { first + i }));
        body.extend(d);
        body.resize(fat.len() * 512, 0);
        first
    };
    for (i, e) in list.iter().enumerate().skip(2) {
        let d = &e.3;
        place[i] = if d.len() >= 4096 {
            (add(d, &mut fat, &mut body), d.len() as u32)
        } else {
            let (first, n) = (short.len() as u32, d.len().div_ceil(64) as u32);
            short.extend((1..=n).map(|i| if i == n { END } else { first + i }));
            small.extend(d);
            small.resize(short.len() * 64, 0);
            (if n == 0 { END } else { first }, d.len() as u32)
        };
    }
    place[0] = (add(&small, &mut fat, &mut body), small.len() as u32);
    let shorts: Vec<u8> = short.iter().flat_map(|v: &u32| v.to_le_bytes()).chain(std::iter::repeat_n(255, (128 - short.len() % 128) % 128 * 4)).collect();
    let short_at = add(&shorts, &mut fat, &mut body);
    let mut dir = vec![];
    for (i, e) in list.iter().enumerate() {
        let mut n: Vec<u8> = e.0.encode_utf16().flat_map(|c| c.to_le_bytes()).collect();
        let len = n.len() as u16 + 2;
        n.resize(64, 0);
        dir.extend(n);
        dir.extend(len.to_le_bytes());
        dir.extend([e.1, 1]);
        dir.extend(links[i].iter().flat_map(|v| v.to_le_bytes()));
        dir.extend([0; 36]);
        dir.extend(place[i].0.to_le_bytes());
        dir.extend(place[i].1.to_le_bytes());
        dir.extend([0; 4]);
    }
    while dir.len() % 512 != 0 {
        dir.extend([0; 68]);
        dir.extend([255; 12]);
        dir.extend([0; 48]);
    }
    let dir_at = add(&dir, &mut fat, &mut body);
    // The table describes itself too. 109 parts fit in the header: 7 MB of macros.
    let mut parts = 1;
    while (fat.len() + parts).div_ceil(128) > parts {
        parts += 1;
    }
    let fat_at = fat.len() as u32;
    fat.extend(std::iter::repeat_n(0xFFFF_FFFD, parts));
    fat.resize(parts * 128, FREE);
    body.extend(fat.iter().flat_map(|v| v.to_le_bytes()));
    let mut o = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    o.extend([0; 16]);
    for v in [0x3Eu16, 3, 0xFFFE, 9, 6, 0, 0, 0] {
        o.extend(v.to_le_bytes());
    }
    for v in [0, parts as u32, dir_at, 0, 4096, short_at, short.len().div_ceil(128) as u32, END, 0] {
        o.extend(v.to_le_bytes());
    }
    o.extend((0..109).flat_map(|i| if i < parts { fat_at + i as u32 } else { FREE }.to_le_bytes()));
    o.extend(body);
    o
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn knows_a_project_without_a_lock() {
        assert_eq!(guard(&project(&[])), Some((false, false)));
    }
    #[test]
    fn packed_text_comes_back() {
        let mut x = 1u32;
        let mut noise = |n: usize, of: u32| (0..n).map(|_| { x = x.wrapping_mul(1664525).wrapping_add(1013904223); (x >> 16) as u8 % of as u8 + 32 }).collect::<Vec<u8>>();
        for n in [0, 1, 3, 15, 16, 17, 4095, 4096, 4097, 9000] {
            for t in [vec![b'a'; n], b"Range(1) = 2\r\n".iter().copied().cycle().take(n).collect(), noise(n, 5)] {
                let p = pack(&t);
                assert_eq!(unpack(&p).unwrap(), t);
                assert!(p.len() <= n + n / 8 + 9);
            }
        }
        let module = |code: Vec<u8>| Module { name: "T".into(), kind: Kind::Module, code: String::from_utf8(code).unwrap() };
        assert!(packs(&module(b"Range(1) = 2\r\n".repeat(900))));
        assert!(!packs(&module(noise(9000, 90))));
    }
}
