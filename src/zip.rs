//! ZIP files: reading every entry, and writing them again.

fn u16_at(b: &[u8], i: usize) -> Option<usize> {
    Some(u16::from_le_bytes(b.get(i..i.checked_add(2)?)?.try_into().ok()?) as usize)
}
fn u32_at(b: &[u8], i: usize) -> Option<usize> {
    Some(u32::from_le_bytes(b.get(i..i.checked_add(4)?)?.try_into().ok()?) as usize)
}

fn u64_at(b: &[u8], i: usize) -> Option<usize> {
    usize::try_from(u64::from_le_bytes(b.get(i..i.checked_add(8)?)?.try_into().ok()?)).ok()
}

/// All files in it, in order: name and content.
pub fn read(b: &[u8]) -> Option<Vec<(String, Vec<u8>)>> {
    const BIG: usize = u32::MAX as usize;
    const MAX_UNPACKED: usize = if cfg!(target_arch = "wasm32") { 256 } else { 512 } * 1024 * 1024;
    let end = (b.len().saturating_sub(65557)..b.len().saturating_sub(21)).rev().find(|&i| b[i..].starts_with(b"PK\x05\x06"))?;
    let (mut at, mut count) = (u32_at(b, end + 16)?, u16_at(b, end + 10)?);
    // ZIP64 keeps the real numbers in a record of its own, whatever the size of the file.
    if at == BIG || count == 0xFFFF {
        let far = u64_at(b, end.checked_sub(20)? + 8)?;
        if !b.get(far..)?.starts_with(b"PK\x06\x06") {
            return None;
        }
        (count, at) = (u64_at(b, far + 32)?, u64_at(b, far + 48)?);
    }
    let mut o = vec![];
    let mut unpacked = 0usize;
    for _ in 0..count {
        if !b.get(at..)?.starts_with(b"PK\x01\x02") {
            return None;
        }
        let (method, mut packed, mut size) = (u16_at(b, at + 10)?, u32_at(b, at + 20)?, u32_at(b, at + 24)?);
        let (name, extra, note, mut head) = (u16_at(b, at + 28)?, u16_at(b, at + 30)?, u16_at(b, at + 32)?, u32_at(b, at + 42)?);
        let names = at + 46;
        let title = String::from_utf8_lossy(b.get(names..names + name)?).replace('\\', "/");
        if !title.ends_with('/') {
            if u16_at(b, at + 8)? & 1 != 0 {
                return None;
            }
            let (mut x, stop) = (names + name, names + name + extra);
            while x + 4 <= stop {
                let (id, len) = (u16_at(b, x)?, u16_at(b, x + 2)?);
                if id == 1 {
                    // Only the numbers that did not fit, in this order.
                    let mut from = x + 4;
                    for v in [&mut size, &mut packed, &mut head] {
                        if *v == BIG {
                            *v = u64_at(b, from)?;
                            from += 8;
                        }
                    }
                }
                x += 4 + len;
            }
            unpacked = unpacked.checked_add(size)?;
            if unpacked > MAX_UNPACKED || !b.get(head..)?.starts_with(b"PK\x03\x04") {
                return None;
            }
            let from = head.checked_add(30)?.checked_add(u16_at(b, head.checked_add(26)?)? + u16_at(b, head + 28)?)?;
            let data = b.get(from..from.checked_add(packed)?)?;
            let data = match method {
                0 if packed == size => data.to_vec(),
                8 => inflate(data, size)?,
                _ => return None,
            };
            if data.len() != size || crc(&data) as usize != u32_at(b, at + 16)? {
                return None;
            }
            o.push((title, data));
        }
        at = names + name + extra + note;
    }
    Some(o)
}

struct Bits<'a> {
    b: &'a [u8],
    at: usize,
    hold: u64,
    n: u32,
}
impl Bits<'_> {
    #[inline]
    fn fill(&mut self) {
        while self.n <= 56 {
            // Past the end come zeros; `inflate` stops once more than a word of them has been used.
            self.hold |= (*self.b.get(self.at).unwrap_or(&0) as u64) << self.n;
            self.at += 1;
            self.n += 8;
        }
    }
    #[inline]
    fn take(&mut self, n: u32) -> usize {
        let v = self.hold & ((1 << n) - 1);
        self.hold >>= n;
        self.n -= n;
        v as usize
    }
    /// The next symbol; 0xFFFF for a code that means nothing.
    #[inline]
    fn sym(&mut self, t: &[u16]) -> usize {
        let e = t[self.hold as usize & (t.len() - 1)];
        self.take((e & 15) as u32);
        if e == 0 { 0xFFFF } else { (e >> 4) as usize }
    }
}

/// A table from the next bits to `symbol << 4 | length`.
fn table(lens: &[u8]) -> Vec<u16> {
    // Most blocks use much shorter codes than the format's 15-bit limit.
    let max = u32::from(lens.iter().copied().max().unwrap_or(0));
    let (mut t, mut code) = (vec![0u16; 1 << max], 0u32);
    for len in 1..=max {
        for (s, _) in lens.iter().enumerate().filter(|x| *x.1 as u32 == len) {
            let first = (code.reverse_bits() >> (32 - len)) as usize;
            for i in (first..t.len()).step_by(1 << len) {
                t[i] = (s as u16) << 4 | len as u16;
            }
            code += 1;
        }
        code <<= 1;
    }
    t
}

/// Unpacks raw deflate data. `size` is a hint, not trusted.
pub fn inflate(b: &[u8], size: usize) -> Option<Vec<u8>> {
    const ORDER: [usize; 19] = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
    let mut out: Vec<u8> = Vec::with_capacity(size.min(b.len().saturating_mul(1032)));
    let mut s = Bits { b, at: 0, hold: 0, n: 0 };
    loop {
        s.fill();
        let last = s.take(1) == 1;
        let (lit, dist) = match s.take(2) {
            0 => {
                s.take(s.n % 8);
                let from = s.at - (s.n / 8) as usize;
                let n = u16_at(b, from)?;
                out.extend_from_slice(b.get(from + 4..from + 4 + n)?);
                s = Bits { b, at: from + 4 + n, hold: 0, n: 0 };
                if last {
                    return Some(out);
                }
                continue;
            }
            1 => {
                let mut l = [8u8; 288];
                l[144..256].fill(9);
                l[256..280].fill(7);
                (table(&l), table(&[5; 30]))
            }
            2 => {
                let (nl, nd, nc) = (s.take(5) + 257, s.take(5) + 1, s.take(4) + 4);
                let mut l = [0u8; 19];
                for &i in &ORDER[..nc] {
                    s.fill();
                    l[i] = s.take(3) as u8;
                }
                let (t, mut l, mut i) = (table(&l), [0u8; 320 + 138], 0);
                while i < nl + nd {
                    s.fill();
                    let (v, n) = match s.sym(&t) {
                        16 => (*l.get(i.wrapping_sub(1))?, 3 + s.take(2)),
                        17 => (0, 3 + s.take(3)),
                        18 => (0, 11 + s.take(7)),
                        v if v < 16 => (v as u8, 1),
                        _ => return None,
                    };
                    l[i..i + n].fill(v);
                    i += n;
                }
                (table(&l[..nl]), table(&l[nl..nl + nd]))
            }
            _ => return None,
        };
        loop {
            s.fill();
            let v = s.sym(&lit);
            if v < 256 {
                out.push(v as u8);
            } else if v == 256 {
                break;
            } else {
                let v = v - 257;
                let len = match v {
                    0..8 => 3 + v,
                    8..28 => {
                        let e = v / 4 - 1;
                        3 + ((4 + v % 4) << e) + s.take(e as u32)
                    }
                    28 => 258,
                    _ => return None,
                };
                let d = s.sym(&dist);
                let d = match d {
                    0..4 => 1 + d,
                    4..30 => {
                        let e = d / 2 - 1;
                        1 + ((2 + d % 2) << e) + s.take(e as u32)
                    }
                    _ => return None,
                };
                let from = out.len().checked_sub(d)?;
                if d >= len {
                    out.extend_from_within(from..from + len);
                } else {
                    for i in from..from + len {
                        out.push(out[i]);
                    }
                }
            }
            if s.at > b.len() + 16 {
                return None;
            }
        }
        if last {
            return Some(out);
        }
    }
}

/// Packs as raw deflate data.
pub fn deflate(d: &[u8]) -> Vec<u8> {
    deflate_member(d, &mut vec![0; 1 << 15], 1)
}

fn deflate_member(d: &[u8], seen: &mut [usize], start: usize) -> Vec<u8> {
    let hash = |i: usize| (u32::from_le_bytes(d[i..i + 4].try_into().unwrap()).wrapping_mul(0x9E37_79B1) >> 17) as usize;
    let mut o = Vec::with_capacity(d.len() / 3 + 16);
    let (mut hold, mut n) = (0u64, 0u32);
    let mut put = |v: u32, len: u32, o: &mut Vec<u8>| {
        hold |= (v as u64) << n;
        n += len;
        while n >= 8 {
            o.push(hold as u8);
            hold >>= 8;
            n -= 8;
        }
    };
    let code = |s: u32| match s {
        0..144 => (0x30 + s, 8),
        144..256 => (0x190 + s - 144, 9),
        256..280 => (s - 256, 7),
        _ => (0xC0 + s - 280, 8),
    };
    let rev = |(v, len): (u32, u32)| (v.reverse_bits() >> (32 - len), len);
    put(3, 3, &mut o);
    let mut i = 0;
    while i < d.len() {
        let (mut len, mut back) = (0, 0);
        if i + 4 <= d.len() {
            let from = std::mem::replace(&mut seen[hash(i)], start + i);
            // Positions belonging to earlier ZIP members are outside this window.
            if from >= start && start + i - from <= 32768 {
                let from = from - start;
                back = i - from;
                len = d[i..].iter().zip(&d[from..]).take(258).take_while(|x| x.0 == x.1).count();
            }
        }
        if len < 4 {
            let (v, l) = rev(code(d[i] as u32));
            put(v, l, &mut o);
            i += 1;
            continue;
        }
        // Lengths and distances come as a power of two, a few steps in it and extra bits.
        let (s, extra, bits) = if len == 258 {
            (285, 0, 0)
        } else if len < 11 {
            (254 + len as u32, 0, 0)
        } else {
            let v = len as u32 - 3;
            let e = v.ilog2() - 2;
            (257 + 4 * (e + 1) + (v >> e) - 4, v & ((1 << e) - 1), e)
        };
        let (v, l) = rev(code(s));
        put(v, l, &mut o);
        put(extra, bits, &mut o);
        let v = back as u32 - 1;
        let (s, extra, bits) = if v < 4 {
            (v, 0, 0)
        } else {
            let e = v.ilog2() - 1;
            (2 * (e + 1) + (v >> e) - 2, v & ((1 << e) - 1), e)
        };
        put(s.reverse_bits() >> 27, 5, &mut o);
        put(extra, bits, &mut o);
        // Remember a few places inside the match too.
        (i + 1..(i + len).min(d.len().saturating_sub(3))).step_by(3).for_each(|k| seen[hash(k)] = start + k);
        i += len;
    }
    put(0, 7, &mut o);
    put(0, 7, &mut o);
    o
}

fn crc(b: &[u8]) -> u32 {
    const T: [u32; 256] = {
        let (mut t, mut i) = ([0; 256], 0);
        while i < 256 {
            let (mut c, mut k) = (i as u32, 0);
            while k < 8 {
                c = if c & 1 == 1 { c >> 1 ^ 0xEDB8_8320 } else { c >> 1 };
                k += 1;
            }
            t[i] = c;
            i += 1;
        }
        t
    };
    !b.iter().fold(!0u32, |c, x| T[((c ^ *x as u32) & 255) as usize] ^ c >> 8)
}

pub fn write(files: &[(String, Vec<u8>)]) -> Vec<u8> {
    let (mut o, mut list) = (vec![], vec![]);
    let mut seen = vec![0; 1 << 15];
    let mut start = 1;
    for (name, data) in files {
        let packed = deflate_member(data, &mut seen, start);
        start += data.len();
        let (method, d) = if packed.len() < data.len() { (8u16, &packed) } else { (0, data) };
        let mut h = vec![20, 0, 0, 0];
        h.extend(method.to_le_bytes());
        // 1 January 1980, so that the same input gives the same file.
        h.extend([0, 0, 0x21, 0]);
        for n in [crc(data), d.len() as u32, data.len() as u32] {
            h.extend(n.to_le_bytes());
        }
        h.extend((name.len() as u16).to_le_bytes());
        h.extend([0, 0]);
        list.extend(b"PK\x01\x02\x14\0");
        list.extend(&h);
        list.extend([0; 10]);
        list.extend((o.len() as u32).to_le_bytes());
        list.extend(name.as_bytes());
        o.extend(b"PK\x03\x04");
        o.extend(h);
        o.extend(name.as_bytes());
        o.extend(d);
    }
    let (at, n) = (o.len() as u32, (files.len() as u16).to_le_bytes());
    let len = list.len() as u32;
    o.extend(list);
    o.extend(b"PK\x05\x06\0\0\0\0");
    o.extend([n, n].concat());
    o.extend(len.to_le_bytes());
    o.extend(at.to_le_bytes());
    o.extend([0, 0]);
    o
}

#[cfg(test)]
mod tests {
    use super::{deflate, deflate_member, table};

    #[test]
    fn short_huffman_codes_cover_every_suffix() {
        assert_eq!(table(&[1, 2, 2]), [1, 18, 1, 34]);
        assert_eq!(table(&[0]), [0]);
    }

    #[test]
    fn compression_history_does_not_cross_members() {
        let first = b"abcdabcdefghijklabcdabcd";
        let second = b"abcdabcdefxyzxyzabcdabcd";
        let mut seen = vec![0; 1 << 15];
        assert_eq!(deflate_member(first, &mut seen, 1), deflate(first));
        assert_eq!(deflate_member(second, &mut seen, 1 + first.len()), deflate(second));
    }
}
