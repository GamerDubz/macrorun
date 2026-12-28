"""Writes src/names.rs: the lists of names that the sources use as N::x, F::x and, for VBA's functions, vba.rs's match."""
import re, glob, os
os.chdir(os.path.dirname(os.path.abspath(__file__)) + '/..')
src = {f.replace(chr(92), '/'): open(f, encoding='utf8').read() for f in glob.glob('src/*.rs') if 'names' not in f}
KEY = {'lookup_name', 'other'}
def used(k): return sorted({m for t in src.values() for m in re.findall(r'(?<![A-Za-z0-9_])%s::([a-z][a-z0-9_]*)' % k, t)} - KEY)
G = used('Func')
f = set(used('F'))
o = '//! Written by tools/names.py: the names that the program knows.\n#![allow(non_camel_case_types)]\n\n'
o += '''macro_rules! names {
    ($t:ident: $($n:ident)*) => {
        #[derive(Clone, Copy, PartialEq, Eq, Debug)]
        #[repr(u16)]
        pub enum $t { $($n,)* other }
        impl $t {
            /// The list is sorted, so half of it goes away with every look.
            pub fn lookup_name(s: &str) -> $t {
                const L: &[(&str, $t)] = &[$((stringify!($n), $t::$n)),*];
                L.binary_search_by(|x| x.0.trim_end_matches('_').cmp(s)).map_or($t::other, |i| L[i].1)
            }
        }
    };
}
'''
for k, l in (('N', used('N')), ('F', sorted(f - KEY)), ('G', G)):
    l = sorted(l, key=lambda n: n.rstrip('_'))
    o += 'names! { %s:\n    %s\n}\n' % (k, '\n    '.join(' '.join(l[i:i+12]) for i in range(0, len(l), 12)))
    print(k, len(l))
open('src/names.rs', 'w', encoding='utf8', newline='\n').write(o)
