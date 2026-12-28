//! Reads VBA source: modules into procedures, and those into a flat list of steps that `run` goes through.

use crate::names::N;
use crate::ole::{Kind, Module};
use crate::run::{Func, func};
use crate::value::{Op as Math, RecType, Type, Val, binary, negate, not, parse as number};
use std::collections::HashMap;
use std::rc::Rc;

/// A name, in small letters, and what the program knows it as.
#[derive(Clone, Debug)]
pub struct Name {
    pub n: N,
    pub s: Rc<str>,
}
impl Name {
    pub fn new(s: &str) -> Name {
        let s = s.to_lowercase();
        Name { n: N::lookup_name(&s), s: s.into() }
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Var {
    Local(usize),
    Global(usize),
    /// A variable of the class that the code belongs to.
    Field(usize),
}
#[derive(Clone, Debug)]
pub struct Arg {
    pub name: Option<Name>,
    /// None where it was left out: f(1, , 3)
    pub ex: Option<Ex>,
}
#[derive(Clone, Debug)]
pub enum Ex {
    Lit(Val),
    Var(Var),
    Me,
    With(usize),
    Call(usize, Vec<Arg>),
    Func(Func, Rc<str>, Vec<Arg>),
    Host(Name, Vec<Arg>),
    /// A sheet or the workbook by the name of its module.
    Doc(Rc<str>),
    Member(Box<Ex>, Name, Vec<Arg>),
    Index(Box<Ex>, Vec<Arg>),
    Bin(Math, Box<(Ex, Ex)>),
    Neg(Box<Ex>),
    Not(Box<Ex>),
    New(Rc<str>),
    TypeOf(Box<Ex>, Rc<str>),
    /// In brackets: passed by value.
    Paren(Box<Ex>),
}

#[derive(Debug)]
pub enum Case {
    Is(Math, Ex),
    To(Ex, Ex),
}
#[derive(Debug)]
pub enum Step {
    Let(Ex, Ex),
    Set(Ex, Ex),
    Do(Ex),
    /// Goes on if true, else jumps.
    If(Ex, usize),
    Jump(usize),
    For { var: Var, id: usize, from: Ex, to: Ex, step: Option<Ex>, out: usize },
    Next { id: usize, var: Var, top: usize },
    Each { id: usize, over: Ex },
    EachNext { id: usize, var: Ex, out: usize },
    With(usize, Ex),
    Select(usize, Ex),
    Case(usize, Vec<Case>, usize),
    OnError(Handler),
    /// None: the same step again.
    Resume(Option<usize>),
    ResumeNext,
    GoSub(usize),
    Return,
    OnGo(Ex, Vec<usize>, bool),
    Exit,
    End,
    ReDim { what: Ex, dims: Vec<(Option<Ex>, Ex)>, ty: Option<Type>, keep: bool },
    Erase(Vec<Ex>),
    Mid(Ex, Ex, Option<Ex>, Ex),
    Open { path: Ex, mode: char, id: Ex },
    Close(Vec<Ex>),
    /// Print # and Write #: what is written, and if a new line follows.
    Print { id: Ex, items: Vec<(Ex, char)>, quote: bool },
    Input { id: Ex, into: Vec<Ex>, line: bool },
    /// Runs into this only when the code is not understood; the text says why.
    Bad(String),
}
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Handler {
    None,
    Next,
    Go(usize),
}

#[derive(Debug, Clone)]
pub struct Decl {
    pub name: Rc<str>,
    pub ty: Type,
    pub dims: Vec<(i32, i32)>,
    /// As New Something
    pub new: Option<Rc<str>>,
}
#[derive(Debug, Clone)]
pub struct Param {
    pub decl: Decl,
    pub by_ref: bool,
    pub optional: bool,
    pub default: Option<Val>,
    pub rest: bool,
}
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Sort {
    Sub,
    Function,
    Get,
    Let,
    Set,
}
#[derive(Debug)]
pub struct Proc {
    /// As it is written.
    pub name: String,
    pub module: usize,
    pub sort: Sort,
    pub private: bool,
    pub params: Vec<Param>,
    /// Parameters first, then the result, then the rest.
    pub locals: Vec<Decl>,
    pub ret: Option<usize>,
    pub steps: Vec<Step>,
    pub lines: Vec<u32>,
    /// How many For, With and Select places it needs.
    pub places: usize,
}
#[derive(Debug, Default)]
pub struct Unit {
    pub name: String,
    pub kind: Option<Kind>,
    /// Of a class: its variables.
    pub fields: Vec<Decl>,
    pub procs: HashMap<String, Vec<usize>>,
}
#[derive(Default, Debug)]
pub struct Program {
    pub units: Vec<Unit>,
    pub procs: Vec<Rc<Proc>>,
    pub globals: Vec<Decl>,
    pub recs: Vec<Rc<RecType>>,
    /// Text compare of `Option Compare Text`, for each unit.
    pub fold: Vec<bool>,
    /// What is used and not known: place and name.
    pub unknown: Vec<(String, u32, String)>,
}
impl Program {
    /// A procedure by its name, or by Module.Name.
    pub fn find(&self, name: &str) -> Option<usize> {
        // 'Book.xlsm'!Module1.Main
        let name = name.rsplit('!').next().unwrap().to_lowercase();
        let (unit, name) = name.rsplit_once('.').map_or((None, &name[..]), |(u, n)| (Some(u), n));
        let hit = |u: &Unit| if unit.is_none_or(|n| u.name.eq_ignore_ascii_case(n)) { u.procs.get(name).map(|p| p[0]) } else { None };
        self.units.iter().filter(|u| u.kind == Some(Kind::Module)).find_map(hit).or_else(|| self.units.iter().find_map(hit))
    }
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Id(Rc<str>),
    /// [A1]
    Bracket(Rc<str>),
    Lit(Lit),
    Sym(&'static str),
    End,
}
#[derive(Clone, Debug)]
struct Lit(Val);
impl PartialEq for Lit {
    fn eq(&self, _: &Lit) -> bool {
        false
    }
}
#[derive(Clone, Debug)]
struct Token {
    t: Tok,
    line: u32,
    /// A blank stands before it.
    gap: bool,
}

type R<T> = Result<T, (u32, String)>;

fn lex(s: &str) -> R<Vec<Token>> {
    const SYMS: [&str; 26] = ["<=", ">=", "<>", ":=", "=", "<", ">", "+", "-", "*", "/", "\\", "^", "&", "(", ")", ",", ".", ":", ";", "!", "#", "@", "%", "$", "?"];
    let mut o: Vec<Token> = vec![];
    // Which #If parts are read.
    let mut on: Vec<(bool, bool)> = vec![];
    let mut joined = false;
    for (line, text) in s.lines().enumerate() {
        let line = line as u32 + 1;
        let t = text.trim();
        if !joined && t.starts_with('#') {
            let low = t.to_lowercase();
            let w: Vec<&str> = low.split_whitespace().collect();
            let yes = |w: &[&str]| {
                let (no, w) = if w.first() == Some(&"not") { (true, &w[1..]) } else { (false, w) };
                w.first().is_some_and(|w| ["vba7", "win64", "win32", "true", "vba6"].contains(&w.trim_matches(['(', ')']))) != no
            };
            match w[0] {
                "#if" => on.push({ let y = yes(&w[1..]); (y, y) }),
                "#elseif" => if let Some(l) = on.last_mut() { let y = !l.1 && yes(&w[1..]); *l = (y, l.1 || y) },
                "#else" => if let Some(l) = on.last_mut() { *l = (!l.1, true) },
                "#end" => drop(on.pop()),
                "#const" => {}
                _ => {}
            }
            if w[0].starts_with(['#']) && w[0].len() > 1 && w[0].as_bytes()[1].is_ascii_alphabetic() {
                continue;
            }
        }
        if on.iter().any(|x| !x.0) {
            continue;
        }
        joined = false;
        let c: Vec<char> = text.chars().collect();
        let (mut i, mut gap) = (0, true);
        while i < c.len() {
            let x = c[i];
            if x.is_whitespace() {
                gap = true;
                i += 1;
                continue;
            }
            let from = i;
            let word = |i: usize| c[i..].iter().take_while(|c| c.is_alphanumeric() || **c == '_').count();
            let t = if x == '\'' {
                break;
            } else if x == '_' && gap && c[i + 1..].iter().all(|c| c.is_whitespace()) {
                joined = true;
                break;
            } else if x.is_alphabetic() || x == '_' {
                i += word(i);
                let w: String = c[from..i].iter().collect();
                let first = o.last().is_none_or(|t| matches!(t.t, Tok::End | Tok::Sym(":")));
                if first && w.eq_ignore_ascii_case("rem") {
                    break;
                }
                // Name$ and the like; but a!b is something else.
                if let Some(s) = c.get(i).filter(|s| "$%&#@".contains(**s) || **s == '!' && !c.get(i + 1).is_some_and(|c| c.is_alphabetic() || *c == '['))
                    && (*s != '&' || !c.get(i + 1).is_some_and(|c| c.is_alphanumeric() || *c == '"'))
                {
                    i += 1;
                }
                Tok::Id(w.into())
            } else if x == '"' {
                let mut t = String::new();
                i += 1;
                loop {
                    match c.get(i) {
                        Some('"') if c.get(i + 1) == Some(&'"') => {
                            t.push('"');
                            i += 2;
                        }
                        Some('"') | None => break,
                        Some(c) => {
                            t.push(*c);
                            i += 1;
                        }
                    }
                }
                i += 1;
                Tok::Lit(Lit(t.into()))
            } else if x.is_ascii_digit() || x == '.' && c.get(i + 1).is_some_and(|c| c.is_ascii_digit()) {
                while i < c.len() && (c[i].is_ascii_digit() || c[i] == '.' || matches!(c[i], 'e' | 'E' | 'd' | 'D') && c.get(i + 1).is_some_and(|n| n.is_ascii_digit() || matches!(n, '+' | '-') && c.get(i + 2).is_some_and(|n| n.is_ascii_digit())) || matches!(c[i], '+' | '-') && matches!(c[i - 1], 'e' | 'E' | 'd' | 'D')) {
                    i += 1;
                }
                let t: String = c[from..i].iter().collect();
                let n = number(&t).ok_or((line, format!("{t} is not a number")))?;
                let whole = !t.contains(['.', 'e', 'E', 'd', 'D']);
                let v = match c.get(i) {
                    Some('&') if !c.get(i + 1).is_some_and(|c| *c == '"' || c.is_alphanumeric()) => { i += 1; Val::Long(n as i32) }
                    Some('#') => { i += 1; Val::Double(n) }
                    Some('!') => { i += 1; Val::Single(n as f32) }
                    Some('@') => { i += 1; Val::Money((n * 1e4).round() as i64) }
                    Some('%') => { i += 1; Val::Int(n as i16) }
                    Some('^') if whole && c.get(i + 1).is_none_or(|c| !c.is_ascii_digit() && *c != ' ') => { i += 1; Val::Big(n as i64) }
                    _ if whole && n <= 32767.0 => Val::Int(n as i16),
                    _ if whole && n <= 2147483647.0 => Val::Long(n as i32),
                    _ => Val::Double(n),
                };
                Tok::Lit(Lit(v))
            } else if x == '&' && c.get(i + 1).is_some_and(|c| matches!(c, 'H' | 'h' | 'O' | 'o')) && c.get(i + 2).is_some_and(|c| c.is_ascii_hexdigit()) {
                i += 2;
                i += c[i..].iter().take_while(|c| c.is_ascii_hexdigit()).count();
                let t: String = c[from..i].iter().collect();
                let long = c.get(i) == Some(&'&');
                i += long as usize;
                let n = number(&t).ok_or((line, format!("{t} is not a number")))?;
                Tok::Lit(Lit(if long { Val::Long(i64::from_str_radix(&t[2..], if matches!(c[from + 1], 'h' | 'H') { 16 } else { 8 }).unwrap_or(0) as i32) } else if t.len() <= 6 { Val::Int(n as i16) } else { Val::Long(n as i32) }))
            } else if x == '#' && c[i + 1..].contains(&'#') && c.get(i + 1).is_some_and(|c| c.is_alphanumeric()) && {
                let t: String = c[i + 1..].iter().take_while(|c| **c != '#').collect();
                crate::format::read_date(&t).is_some()
            } {
                let t: String = c[i + 1..].iter().take_while(|c| **c != '#').collect();
                i += t.chars().count() + 2;
                Tok::Lit(Lit(Val::Date(crate::format::read_date(&t).unwrap())))
            } else if x == '[' {
                let t: String = c[i + 1..].iter().take_while(|c| **c != ']').collect();
                i += t.chars().count() + 2;
                Tok::Bracket(t.into())
            } else {
                let two: String = c[i..(i + 2).min(c.len())].iter().collect();
                let one = x.to_string();
                let s = SYMS.iter().find(|s| **s == two).or(SYMS.iter().find(|s| **s == one)).ok_or((line, format!("cannot read {x}")))?;
                i += s.len();
                Tok::Sym(s)
            };
            o.push(Token { t, line, gap });
            gap = false;
        }
        if !joined {
            o.push(Token { t: Tok::End, line, gap: true });
        }
    }
    o.push(Token { t: Tok::End, line: s.lines().count() as u32 + 1, gap: true });
    Ok(o)
}

/// What a name means in the part of the code that is being read.
#[derive(Clone, Debug)]
enum Meaning {
    Var(Var),
    Const(Val),
    Proc(usize),
}
#[derive(Default)]
struct Scope {
    names: HashMap<String, Meaning>,
}
struct Head {
    unit: usize,
    at: usize,
    proc_: Proc,
}

struct Parser<'a> {
    t: Vec<Token>,
    at: usize,
    p: &'a mut Program,
    unit: usize,
    explicit: bool,
    base: i32,
    /// Private names of the module, then names all can see.
    own: &'a [Scope],
    all: &'a Scope,
    types: &'a HashMap<String, usize>,
    enums: &'a HashMap<String, HashMap<String, Val>>,
    local: HashMap<String, Meaning>,
    /// Constants in the order they are read, before scopes are ready.
    locals: Vec<Decl>,
    steps: Vec<Step>,
    lines: Vec<u32>,
    places: usize,
    withs: Vec<usize>,
    /// What Exit For and Exit Do jump out of, to be filled in.
    outs: Vec<(char, Vec<usize>)>,
    labels: HashMap<String, usize>,
    /// Jumps to labels that may come later: which step, which label.
    wants: Vec<(usize, usize, String, u32)>,
    declared: &'a [String],
}

/// Constants of Excel and VBA.
pub fn constant(name: &str) -> Option<Val> {
    const VB: &str = "vbok=1 vbcancel=2 vbabort=3 vbretry=4 vbignore=5 vbyes=6 vbno=7 vbokonly=0 vbokcancel=1 vbabortretryignore=2 vbyesnocancel=3 vbyesno=4 vbretrycancel=5 vbcritical=16 vbquestion=32 vbexclamation=48 vbinformation=64 vbdefaultbutton1=0 vbdefaultbutton2=256 vbdefaultbutton3=512 vbapplicationmodal=0 vbsystemmodal=4096 vbempty=0 vbnull=1 vbinteger=2 vblong=3 vbsingle=4 vbdouble=5 vbcurrency=6 vbdate=7 vbstring=8 vbobject=9 vberror=10 vbboolean=11 vbvariant=12 vbdecimal=14 vbbyte=17 vblonglong=20 vbarray=8192 vbuserdefinedtype=36 vbbinarycompare=0 vbtextcompare=1 vbdatabasecompare=2 vbusecompareoption=-1 vbsunday=1 vbmonday=2 vbtuesday=3 vbwednesday=4 vbthursday=5 vbfriday=6 vbsaturday=7 vbusesystemdayofweek=0 vbusesystem=0 vbfirstjan1=1 vbfirstfourdays=2 vbfirstfullweek=3 vbgeneraldate=0 vblongdate=1 vbshortdate=2 vblongtime=3 vbshorttime=4 vbuppercase=1 vblowercase=2 vbpropercase=3 vbunicode=64 vbfromunicode=128 vbtrue=-1 vbfalse=0 vbusedefault=-2 vbblack=0 vbred=255 vbgreen=65280 vbyellow=65535 vbblue=16711680 vbmagenta=16711935 vbcyan=16776960 vbwhite=16777215 vbobjecterror=-2147221504 vbnormal=0 vbreadonly=1 vbhidden=2 vbsystem=4 vbvolume=8 vbdirectory=16 vbarchive=32 vbmodeless=0 vbmodal=1 msofalse=0 msotrue=-1 msofiledialogfilepicker=3 msofiledialogfolderpicker=4 msofiledialogopen=1 msofiledialogsaveas=2 msoautomationsecuritylow=1 msoautomationsecuritybyui=2 msoautomationsecurityforcedisable=3 forreading=1 forwriting=2 forappending=8";
    let find = |l: &str, end: char| {
        let from = if l.starts_with(name) && l[name.len()..].starts_with('=') { 0 } else { l.find(&format!("{end}{name}="))? + 1 };
        l[from + name.len() + 1..].split(end).next()?.trim().parse::<i32>().ok()
    };
    Some(match name {
        "true" => Val::Bool(true),
        "false" => Val::Bool(false),
        "empty" => Val::Empty,
        "null" => Val::Null,
        "nothing" => Val::Obj(crate::run::Obj::Nothing),
        "vbcrlf" | "vbnewline" => "\r\n".into(),
        "vbcr" => "\r".into(),
        "vblf" => "\n".into(),
        "vbtab" => "\t".into(),
        "vbnullchar" => "\0".into(),
        "vbnullstring" => "".into(),
        "vbback" => "\u{8}".into(),
        "vbformfeed" => "\u{C}".into(),
        "vbverticaltab" => "\u{B}".into(),
        _ if name.starts_with("xl") => Val::Long(find(include_str!("xl.txt"), '\n')?),
        _ => Val::Long(find(VB, ' ')?),
    })
}

pub type CompileError = (String, u32, String);

pub fn compile(mods: &[Module]) -> Result<Program, CompileError> {
    let mut p = Program::default();
    let mut own = Vec::<Scope>::new();
    let mut all = Scope::default();
    let mut types = HashMap::<String, usize>::new();
    let mut enums = HashMap::<String, HashMap<String, Val>>::new();
    let mut declared: Vec<String> = vec![];
    let mut tokens = vec![];
    for m in mods {
        // Lines keep their numbers without the hidden ones at the top, as the editor of Excel counts them.
        let code: String = visible(&m.code);
        tokens.push(lex(&code).map_err(|e| (m.name.clone(), e.0, e.1))?);
        p.units.push(Unit { name: m.name.clone(), kind: Some(m.kind), ..Default::default() });
        own.push(Scope::default());
    }
    // Names of types first: any declaration may use them.
    for t in &tokens {
        for w in t.windows(2) {
            if let [Token { t: Tok::Id(a), .. }, Token { t: Tok::Id(b), .. }] = w
                && a.eq_ignore_ascii_case("type")
            {
                let n = types.len();
                types.entry(b.to_lowercase()).or_insert(n);
            }
        }
    }
    p.recs = vec![Default::default(); types.len()];
    let mut heads: Vec<Head> = vec![];
    let mut opts = vec![];
    // Constants may use those of modules that come later, so a second look may be needed.
    for turn in 0..2 {
        for (u, t) in tokens.iter().enumerate() {
            let mut q = Parser {
                t: t.clone(), at: 0, p: &mut p, unit: u, explicit: false, base: 0, own: &own, all: &all, types: &types, enums: &enums, local: HashMap::new(), locals: vec![], steps: vec![], lines: vec![], places: 0, withs: vec![], outs: vec![], labels: HashMap::new(), wants: vec![], declared: &declared,
            };
            let r = q.top(turn == 1).map_err(|e| (mods[u].name.clone(), e.0, e.1))?;
            let o = (q.explicit, q.base, r.fold);
            for (k, v, public) in r.names {
                if public && mods[u].kind == Kind::Module {
                    all.names.insert(k.clone(), v.clone());
                }
                own[u].names.insert(k, v);
            }
            enums.extend(r.enums);
            declared.extend(r.declared);
            if turn == 1 {
                heads.extend(r.heads);
                opts.push(o);
                p.fold.push(o.2);
            }
        }
    }
    for (i, h) in heads.iter().enumerate() {
        let key = h.proc_.name.to_lowercase();
        p.units[h.unit].procs.entry(key.clone()).or_default().push(i);
        if !matches!(own[h.unit].names.get(&key), Some(Meaning::Proc(_))) || matches!(h.proc_.sort, Sort::Get | Sort::Function) {
            own[h.unit].names.insert(key.clone(), Meaning::Proc(i));
        }
        if mods[h.unit].kind == Kind::Module && !h.proc_.private {
            all.names.entry(key).or_insert(Meaning::Proc(i));
        }
    }
    // Arrays and calls look alike, so the bodies come once everything is known.
    p.procs = heads.iter().map(|h| Rc::new(Proc { name: h.proc_.name.clone(), module: h.unit, sort: h.proc_.sort, private: h.proc_.private, params: h.proc_.params.clone(), locals: vec![], ret: None, steps: vec![], lines: vec![], places: 0 })).collect();
    for (i, h) in heads.into_iter().enumerate() {
        let o = &opts[h.unit];
        let mut q = Parser {
            t: tokens[h.unit].clone(), at: h.at, p: &mut p, unit: h.unit, explicit: o.0, base: o.1, own: &own, all: &all, types: &types, enums: &enums, local: HashMap::new(), locals: vec![], steps: vec![], lines: vec![], places: 0, withs: vec![], outs: vec![], labels: HashMap::new(), wants: vec![], declared: &declared,
        };
        let done = q.body(h.proc_).map_err(|e| (mods[h.unit].name.clone(), e.0, e.1))?;
        p.procs[i] = Rc::new(done);
    }
    Ok(p)
}

/// The code without the lines that the editor hides.
pub fn visible(code: &str) -> String {
    let code = code.replace("\r\n", "\n");
    // Classes and forms start with a block in BEGIN ... END.
    let code = match code.trim_start().get(..7).filter(|v| v.eq_ignore_ascii_case("version")) {
        Some(_) => code.find("\nEND\n").or(code.find("\nEnd\n")).map_or(code.clone(), |i| code[i + 5..].to_string()),
        None => code,
    };
    let keep: Vec<&str> = code.split('\n').skip_while(|l| l.starts_with("Attribute ")).filter(|l| !l.starts_with("Attribute ")).collect();
    keep.join("\n")
}

#[derive(Default)]
struct Top {
    names: Vec<(String, Meaning, bool)>,
    enums: HashMap<String, HashMap<String, Val>>,
    declared: Vec<String>,
    heads: Vec<Head>,
    fold: bool,
}

impl Parser<'_> {
    fn peek(&self) -> &Tok {
        &self.t[self.at].t
    }
    fn line(&self) -> u32 {
        self.t[self.at].line
    }
    fn next(&mut self) -> Tok {
        let t = self.t[self.at].t.clone();
        if self.at + 1 < self.t.len() {
            self.at += 1;
        }
        t
    }
    fn err<T>(&self, s: impl Into<String>) -> R<T> {
        Err((self.line(), s.into()))
    }
    fn is(&self, w: &str) -> bool {
        self.is_at(self.at, w)
    }
    fn is_at(&self, i: usize, w: &str) -> bool {
        match self.t.get(i).map(|t| &t.t) {
            Some(Tok::Id(s)) => s.eq_ignore_ascii_case(w),
            Some(Tok::Sym(s)) => *s == w,
            _ => false,
        }
    }
    fn eat(&mut self, w: &str) -> bool {
        let y = self.is(w);
        if y {
            self.at += 1;
        }
        y
    }
    fn want(&mut self, w: &str) -> R<()> {
        if self.eat(w) { Ok(()) } else { self.err(format!("expected {w}, found {}", self.shown())) }
    }
    fn shown(&self) -> String {
        match self.peek() {
            Tok::Id(s) => s.to_string(),
            Tok::Bracket(s) => format!("[{s}]"),
            Tok::Lit(l) => l.0.text().map_or("a value".into(), |t| t.to_string()),
            Tok::Sym(s) => s.to_string(),
            Tok::End => "the end of the line".into(),
        }
    }
    fn ident(&mut self) -> R<Rc<str>> {
        match self.next() {
            Tok::Id(s) | Tok::Bracket(s) => Ok(s),
            _ => {
                self.at -= 1;
                self.err(format!("expected a name, found {}", self.shown()))
            }
        }
    }
    fn ends(&self) -> bool {
        matches!(self.peek(), Tok::End | Tok::Sym(":")) || self.is("else") && !self.outs.is_empty()
    }
    fn skip_line(&mut self) {
        while *self.peek() != Tok::End {
            self.at += 1;
        }
    }

    /// The declarations of a module and where its procedures start.
    fn top(&mut self, last: bool) -> R<Top> {
        let mut o = Top::default();
        while self.at + 1 < self.t.len() {
            if matches!(self.peek(), Tok::End | Tok::Sym(":")) {
                self.at += 1;
                continue;
            }
            let (mut public, mut private, mut set) = (false, false, false);
            loop {
                if self.eat("public") || self.eat("global") {
                    (public, set) = (true, true);
                } else if self.eat("private") {
                    (private, set) = (true, true);
                } else if self.eat("friend") || self.eat("static") {
                } else {
                    break;
                }
            }
            if self.eat("option") {
                if self.eat("explicit") {
                    self.explicit = true;
                } else if self.eat("base") {
                    self.base = self.is_one() as i32;
                } else if self.eat("compare") {
                    o.fold = self.eat("text");
                }
                self.skip_line();
            } else if self.is("sub") || self.is("function") || self.is("property") {
                let word = self.ident()?.to_lowercase();
                let sort = match &word[..] {
                    "sub" => Sort::Sub,
                    "function" => Sort::Function,
                    _ => {
                        if self.eat("get") { Sort::Get } else if self.eat("let") { Sort::Let } else { self.want("set")?; Sort::Set }
                    }
                };
                let name = self.ident()?.to_string();
                let at = self.at;
                if last {
                    let (params, _) = self.params()?;
                    o.heads.push(Head { unit: self.unit, at, proc_: Proc { name, module: self.unit, sort, private, params, locals: vec![], ret: None, steps: vec![], lines: vec![], places: 0 } });
                }
                while !(self.is("end") && self.is_at(self.at + 1, &word)) {
                    if self.at + 1 >= self.t.len() {
                        return self.err(format!("End {word} is missing"));
                    }
                    self.at += 1;
                }
                self.skip_line();
            } else if self.eat("type") {
                let name = self.ident()?.to_lowercase();
                let (mut names, mut fields) = (vec![], vec![]);
                self.skip_line();
                while !self.is("end") {
                    if *self.peek() == Tok::End {
                        self.at += 1;
                        if self.at + 1 >= self.t.len() {
                            return self.err("End Type is missing");
                        }
                        continue;
                    }
                    let d = self.decl(last)?;
                    names.push(d.name.to_lowercase().into());
                    fields.push((d.ty, d.dims));
                }
                let i = self.types[&name];
                self.p.recs[i] = Rc::new(RecType { names: Rc::new(names), fields });
                self.skip_line();
            } else if self.eat("enum") {
                let name = self.ident()?.to_lowercase();
                let (mut next, mut list) = (0, HashMap::new());
                self.skip_line();
                while !self.is("end") {
                    if *self.peek() == Tok::End {
                        self.at += 1;
                        if self.at + 1 >= self.t.len() {
                            return self.err("End Enum is missing");
                        }
                        continue;
                    }
                    let k = self.ident()?.to_lowercase();
                    if self.eat("=") {
                        let e = self.expr()?;
                        next = match fold(&e).and_then(|v| v.long().ok()) {
                            Some(n) => n,
                            None if !last => 0,
                            None => return self.err("this is not a constant"),
                        };
                    }
                    self.local.insert(k.clone(), Meaning::Const(Val::Long(next)));
                    o.names.push((k.clone(), Meaning::Const(Val::Long(next)), !private));
                    list.insert(k, Val::Long(next));
                    next += 1;
                }
                o.enums.insert(name, list);
                self.skip_line();
            } else if self.eat("declare") {
                self.eat("ptrsafe");
                self.at += 1;
                o.declared.push(self.ident()?.to_lowercase());
                self.skip_line();
            } else if self.eat("const") {
                for (k, v) in self.consts(last)? {
                    self.local.insert(k.clone(), Meaning::Const(v.clone()));
                    o.names.push((k, Meaning::Const(v), public));
                }
            } else if self.eat("implements") || self.eat("event") || self.eat("attribute") || self.is("deftype") {
                self.skip_line();
            } else if self.eat("dim") || set {
                self.eat("withevents");
                loop {
                    let d = self.decl(last)?;
                    let class = matches!(self.p.units[self.unit].kind, Some(Kind::Class | Kind::Form));
                    if last {
                        let k = d.name.to_lowercase();
                        let v = if class {
                            self.p.units[self.unit].fields.push(d);
                            Var::Field(self.p.units[self.unit].fields.len() - 1)
                        } else {
                            self.p.globals.push(d);
                            Var::Global(self.p.globals.len() - 1)
                        };
                        o.names.push((k, Meaning::Var(v), public));
                    }
                    if !self.eat(",") {
                        break;
                    }
                }
                if !self.ends() {
                    return self.err(format!("did not expect {}", self.shown()));
                }
            } else {
                return self.err(format!("did not expect {} outside a procedure", self.shown()));
            }
        }
        Ok(o)
    }
    fn is_one(&self) -> bool {
        matches!(self.peek(), Tok::Lit(l) if l.0.num().is_ok_and(|n| n == 1.0))
    }
    fn consts(&mut self, last: bool) -> R<Vec<(String, Val)>> {
        let mut o = vec![];
        loop {
            let k = self.ident()?.to_lowercase();
            let ty = if self.eat("as") { self.ty()?.0 } else { Type::Variant };
            self.want("=")?;
            let e = self.expr()?;
            match fold(&e) {
                Some(v) => {
                    let v = v.to(&ty).map_err(|e| (self.line(), e.0.1))?;
                    self.local.insert(k.clone(), Meaning::Const(v.clone()));
                    o.push((k, v));
                }
                None if last => return self.err(format!("{k} is not a constant")),
                None => {}
            }
            if !self.eat(",") {
                return Ok(o);
            }
        }
    }
    fn ty(&mut self) -> R<(Type, Option<Rc<str>>)> {
        let new = self.eat("new");
        let mut name = self.ident()?;
        while self.eat(".") {
            name = self.ident()?;
        }
        let t = match &name.to_lowercase()[..] {
            "variant" => Type::Variant,
            "boolean" => Type::Bool,
            "byte" => Type::Byte,
            "integer" => Type::Int,
            "long" => Type::Long,
            "longlong" | "longptr" => Type::Big,
            "single" => Type::Single,
            "double" => Type::Double,
            "currency" => Type::Money,
            "date" => Type::Date,
            "string" if self.is("*") => {
                self.at += 1;
                let e = self.unary()?;
                Type::Fixed(fold(&e).and_then(|v| v.long().ok()).unwrap_or(0).max(0) as usize)
            }
            "string" => Type::Str,
            n if self.types.contains_key(n) => Type::Rec(self.types[n]),
            n if self.enums.contains_key(n) || n.starts_with("xl") || n.starts_with("vb") => Type::Long,
            _ => Type::Obj,
        };
        Ok((t, new.then(|| name.to_lowercase().into())))
    }
    /// name(1 To 3) As Type
    fn decl(&mut self, last: bool) -> R<Decl> {
        let name = self.ident()?;
        // The sign behind a name is gone by now; it is rare next to As.
        let sign = self.sign();
        let (mut dims, mut open) = (vec![], false);
        if self.eat("(") {
            open = true;
            while !self.eat(")") {
                let e = self.expr()?;
                let a = fold(&e).and_then(|v| v.long().ok());
                let (lo, hi) = if self.eat("to") { let e = self.expr()?; (a, fold(&e).and_then(|v| v.long().ok())) } else { (Some(self.base), a) };
                match (lo, hi) {
                    (Some(a), Some(b)) if b >= a - 1 && (b as i64 - a as i64) < 50_000_000 => dims.push((a, b)),
                    _ if !last => dims.push((0, 0)),
                    _ => return self.err("array bounds must be constants"),
                }
                self.eat(",");
            }
        }
        let (mut ty, new) = if self.eat("as") { self.ty()? } else { (sign, None) };
        if open && dims.is_empty() {
            ty = Type::Arr(Box::new(ty));
        }
        Ok(Decl { name, ty, dims, new })
    }
    /// The type that a sign such as $ behind the last name stands for.
    fn sign(&self) -> Type {
        Type::Variant
    }
    fn params(&mut self) -> R<(Vec<Param>, Type)> {
        let mut o = vec![];
        if self.eat("(") {
            while !self.eat(")") {
                let (mut by_ref, mut optional, mut rest) = (true, false, false);
                loop {
                    if self.eat("byval") {
                        by_ref = false;
                    } else if self.eat("optional") {
                        optional = true;
                    } else if self.eat("paramarray") {
                        rest = true;
                    } else if !self.eat("byref") {
                        break;
                    }
                }
                let decl = self.decl(true)?;
                let default = if self.eat("=") { let e = self.expr()?; Some(match fold(&e) { Some(v) => v, None => return self.err("the default is not a constant") }) } else { None };
                o.push(Param { decl, by_ref, optional, default, rest });
                if !self.eat(",") {
                    self.want(")")?;
                    break;
                }
            }
        }
        let ty = if self.eat("as") { let t = self.ty()?.0; if self.eat("(") { self.want(")")?; Type::Arr(Box::new(t)) } else { t } } else { Type::Variant };
        Ok((o, ty))
    }

    fn slot(&mut self, d: Decl) -> usize {
        self.local.insert(d.name.to_lowercase(), Meaning::Var(Var::Local(self.locals.len())));
        self.locals.push(d);
        self.locals.len() - 1
    }
    fn body(&mut self, mut p: Proc) -> R<Proc> {
        let (params, ty) = self.params()?;
        for q in &params {
            self.slot(q.decl.clone());
        }
        if matches!(p.sort, Sort::Function | Sort::Get) {
            p.ret = Some(self.slot(Decl { name: p.name.to_lowercase().into(), ty, dims: vec![], new: None }));
        }
        let end = match p.sort { Sort::Sub => "sub", Sort::Function => "function", _ => "property" };
        self.block(&[&["end", end]])?;
        for (step, k, label, line) in std::mem::take(&mut self.wants) {
            let Some(&to) = self.labels.get(&label) else { return Err((line, format!("there is no label {label}"))) };
            match &mut self.steps[step] {
                Step::Jump(t) | Step::GoSub(t) | Step::OnError(Handler::Go(t)) | Step::Resume(Some(t)) => *t = to,
                Step::OnGo(_, l, _) => l[k] = to,
                _ => {}
            }
        }
        p.params = params;
        p.locals = std::mem::take(&mut self.locals);
        p.steps = std::mem::take(&mut self.steps);
        p.lines = std::mem::take(&mut self.lines);
        p.places = self.places;
        Ok(p)
    }
    fn push(&mut self, s: Step) -> usize {
        self.steps.push(s);
        self.lines.push(self.t[self.at.saturating_sub(1)].line);
        self.steps.len() - 1
    }
    fn place(&mut self) -> usize {
        self.places += 1;
        self.places - 1
    }
    /// Steps until one of these word pairs, which is not taken.
    fn block(&mut self, ends: &[&[&str]]) -> R<()> {
        loop {
            while matches!(self.peek(), Tok::End | Tok::Sym(":")) {
                if self.at + 1 >= self.t.len() {
                    return self.err(format!("{} is missing", ends[0].join(" ")));
                }
                self.at += 1;
            }
            if ends.iter().any(|e| e.iter().enumerate().all(|(i, w)| self.is_at(self.at + i, w))) {
                return Ok(());
            }
            self.statement()?;
            if !self.ends() {
                return self.err(format!("did not expect {}", self.shown()));
            }
        }
    }
    /// Fills in where a jump goes: to what comes next.
    fn here(&mut self, i: usize) {
        let to = self.steps.len();
        match &mut self.steps[i] {
            Step::If(_, t) | Step::Jump(t) | Step::Case(_, _, t) | Step::For { out: t, .. } | Step::EachNext { out: t, .. } => *t = to,
            _ => {}
        }
    }
    fn label(&mut self, step: usize, k: usize) -> R<()> {
        let l = match self.next() {
            Tok::Id(s) => s.to_lowercase(),
            Tok::Lit(l) => l.0.text().map(|t| t.to_string()).unwrap_or_default(),
            _ => return self.err("expected a label"),
        };
        self.wants.push((step, k, l, self.line()));
        Ok(())
    }

    fn statement(&mut self) -> R<()> {
        // A label or a line number.
        if let Tok::Lit(l) = self.peek().clone()
            && matches!(l.0, Val::Int(_) | Val::Long(_))
        {
            self.labels.insert(l.0.text().unwrap().to_string(), self.steps.len());
            self.at += 1;
            self.eat(":");
            return if self.ends() { Ok(()) } else { self.statement() };
        }
        let Tok::Id(first) = self.peek().clone() else {
            if self.is(".") || self.is("!") || matches!(self.peek(), Tok::Bracket(_)) {
                return self.assign_or_call();
            }
            return self.err(format!("did not expect {}", self.shown()));
        };
        let word = first.to_lowercase();
        if self.is_at(self.at + 1, ":") && !self.is_at(self.at + 1, ":=") && self.at > 0 && self.t[self.at - 1].t == Tok::End && !matches!(&word[..], "else" | "stop" | "end" | "beep" | "return" | "wend" | "loop") && !self.known(&word) {
            self.labels.insert(word, self.steps.len());
            self.at += 1;
            return Ok(());
        }
        let after = |s: &Self, w: &str| s.is_at(s.at + 1, w);
        // A word such as Name or Line may also be a variable.
        if after(self, "=") || after(self, ".") && word != "debug" {
            return self.assign_or_call();
        }
        self.at += 1;
        match &word[..] {
            "dim" | "static" => loop {
                let mut d = self.decl(true)?;
                let k = d.name.to_lowercase();
                if word == "static" {
                    d.name = k.clone().into();
                    self.p.globals.push(d);
                    self.local.insert(k, Meaning::Var(Var::Global(self.p.globals.len() - 1)));
                } else {
                    if matches!(self.local.get(&k), Some(Meaning::Var(Var::Local(_)))) {
                        return self.err(format!("{k} is declared twice"));
                    }
                    self.slot(d);
                }
                if !self.eat(",") {
                    return Ok(());
                }
            },
            "const" => drop(self.consts(true)?),
            "let" => {
                let to = self.place_ex()?;
                self.want("=")?;
                let v = self.expr()?;
                self.push(Step::Let(to, v));
            }
            "set" => {
                let to = self.place_ex()?;
                self.want("=")?;
                let v = self.expr()?;
                self.push(Step::Set(to, v));
            }
            "call" => {
                let e = self.place_ex()?;
                self.push(Step::Do(e));
            }
            "if" => {
                let c = self.expr()?;
                self.want("then")?;
                let mut no = self.push(Step::If(c, 0));
                if self.ends() && !self.is("else") && *self.peek() == Tok::End {
                    let mut done = vec![];
                    loop {
                        self.block(&[&["end", "if"], &["endif"], &["elseif"], &["else"]])?;
                        if self.eat("endif") {
                            self.here(no);
                            break;
                        }
                        if self.eat("end") {
                            self.at += 1;
                            self.here(no);
                            break;
                        }
                        done.push(self.push(Step::Jump(0)));
                        self.here(no);
                        if self.eat("elseif") || self.is_at(self.at + 1, "if") && self.t[self.at + 1].line == self.line() && { self.at += 2; true } {
                            let c = self.expr()?;
                            self.want("then")?;
                            no = self.push(Step::If(c, 0));
                        } else {
                            self.at += 1;
                            self.block(&[&["end", "if"], &["endif"]])?;
                            if !self.eat("endif") {
                                self.at += 2;
                            }
                            break;
                        }
                    }
                    done.into_iter().for_each(|d| self.here(d));
                } else {
                    // On one line; Else inside belongs to the nearest If.
                    self.outs.push(('i', vec![]));
                    self.one_line()?;
                    if self.eat("else") {
                        let out = self.push(Step::Jump(0));
                        self.here(no);
                        self.one_line()?;
                        no = out;
                    }
                    self.here(no);
                    self.outs.pop();
                }
            }
            "for" => {
                let id = self.place();
                if self.eat("each") {
                    let name = self.ident()?;
                    let var = self.name(name)?;
                    self.want("in")?;
                    let over = self.expr()?;
                    self.push(Step::Each { id, over });
                    let top = self.push(Step::EachNext { id, var, out: 0 });
                    self.looped('f', top, &[&["next"]])?;
                    self.at += 1;
                    self.push(Step::Jump(top));
                    self.here(top);
                } else {
                    let name = self.ident()?;
                    let Ex::Var(var) = self.name(name)? else { return self.err("the counter of For must be a variable") };
                    self.want("=")?;
                    let from = self.expr()?;
                    self.want("to")?;
                    let to = self.expr()?;
                    let step = if self.eat("step") { Some(self.expr()?) } else { None };
                    let top = self.push(Step::For { var, id, from, to, step, out: 0 });
                    self.looped('f', top, &[&["next"]])?;
                    self.at += 1;
                    self.push(Step::Next { id, var, top: top + 1 });
                    self.here(top);
                }
                if let Some((_, l)) = self.outs.pop() {
                    l.into_iter().for_each(|i| self.here(i));
                }
                // Next i, j ends two loops: put the word back for the outer one.
                if matches!(self.peek(), Tok::Id(_)) && !self.is("else") {
                    self.at += 1;
                    if self.is(",") {
                        self.t[self.at].t = Tok::Id("next".into());
                        self.t.insert(self.at, Token { t: Tok::End, line: self.line(), gap: true });
                    }
                }
            }
            "do" => {
                let top = self.steps.len();
                let mut test = None;
                if self.is("while") || self.is("until") {
                    let until = self.eat("until") || !self.eat("while");
                    let c = self.expr()?;
                    test = Some(self.push(Step::If(if until { Ex::Not(Box::new(as_bool(c))) } else { c }, 0)));
                }
                self.looped('d', top, &[&["loop"]])?;
                self.at += 1;
                if self.is("while") || self.is("until") {
                    let until = self.eat("until") || !self.eat("while");
                    let c = self.expr()?;
                    let i = self.push(Step::If(if until { Ex::Not(Box::new(as_bool(c))) } else { c }, 0));
                    self.push(Step::Jump(top));
                    self.here(i);
                } else {
                    self.push(Step::Jump(top));
                }
                if let Some(t) = test {
                    self.here(t);
                }
                if let Some((_, l)) = self.outs.pop() {
                    l.into_iter().for_each(|i| self.here(i));
                }
            }
            "while" => {
                let top = self.steps.len();
                let c = self.expr()?;
                let t = self.push(Step::If(c, 0));
                self.block(&[&["wend"]])?;
                self.at += 1;
                self.push(Step::Jump(top));
                self.here(t);
            }
            "with" => {
                let id = self.place();
                let e = self.expr()?;
                self.push(Step::With(id, e));
                self.withs.push(id);
                self.block(&[&["end", "with"]])?;
                self.at += 2;
                self.withs.pop();
            }
            "select" => {
                self.want("case")?;
                let id = self.place();
                let e = self.expr()?;
                self.push(Step::Select(id, e));
                while matches!(self.peek(), Tok::End | Tok::Sym(":")) {
                    self.at += 1;
                }
                let mut done = vec![];
                while self.eat("case") {
                    let mut test = None;
                    if !self.eat("else") {
                        let mut l = vec![];
                        loop {
                            let is = self.eat("is");
                            let op = match self.peek() { Tok::Sym(s) => compare(s), _ => None };
                            l.push(match op {
                                Some(op) => {
                                    self.at += 1;
                                    Case::Is(op, self.expr()?)
                                }
                                None if is => return self.err("expected a comparison after Is"),
                                None => {
                                    let a = self.expr()?;
                                    if self.eat("to") { Case::To(a, self.expr()?) } else { Case::Is(Math::Eq, a) }
                                }
                            });
                            if !self.eat(",") {
                                break;
                            }
                        }
                        test = Some(self.push(Step::Case(id, l, 0)));
                    }
                    self.block(&[&["end", "select"], &["case"]])?;
                    done.push(self.push(Step::Jump(0)));
                    if let Some(t) = test {
                        self.here(t);
                    }
                }
                self.want("end")?;
                self.at += 1;
                done.into_iter().for_each(|d| self.here(d));
            }
            "exit" => {
                let kind = if self.eat("for") { 'f' } else if self.eat("do") { 'd' } else { self.at += 1; 'p' };
                if kind == 'p' {
                    self.push(Step::Exit);
                } else {
                    let i = self.push(Step::Jump(0));
                    match self.outs.iter_mut().rev().find(|o| o.0 == kind) {
                        Some(o) => o.1.push(i),
                        None => return self.err("this Exit is outside a loop"),
                    }
                }
            }
            "goto" => {
                let i = self.push(Step::Jump(0));
                self.label(i, 0)?;
            }
            "gosub" => {
                let i = self.push(Step::GoSub(0));
                self.label(i, 0)?;
            }
            "return" => drop(self.push(Step::Return)),
            "on" if self.eat("error") => {
                if self.eat("resume") {
                    self.want("next")?;
                    self.push(Step::OnError(Handler::Next));
                } else {
                    self.want("goto")?;
                    if self.eat("-") || matches!(self.peek(), Tok::Lit(l) if l.0.num().is_ok_and(|n| n == 0.0)) {
                        self.at += 1;
                        self.push(Step::OnError(Handler::None));
                    } else {
                        let i = self.push(Step::OnError(Handler::Go(0)));
                        self.label(i, 0)?;
                    }
                }
            }
            "on" => {
                let e = self.expr()?;
                let sub = self.eat("gosub") || { self.want("goto")?; false };
                let i = self.push(Step::OnGo(e, vec![], sub));
                let mut k = 0;
                loop {
                    if let Step::OnGo(_, l, _) = &mut self.steps[i] {
                        l.push(0);
                    }
                    self.label(i, k)?;
                    k += 1;
                    if !self.eat(",") {
                        break;
                    }
                }
            }
            "resume" => {
                if self.eat("next") {
                    self.push(Step::ResumeNext);
                } else if self.ends() || matches!(self.peek(), Tok::Lit(l) if l.0.num().is_ok_and(|n| n == 0.0)) {
                    if !self.ends() {
                        self.at += 1;
                    }
                    self.push(Step::Resume(None));
                } else {
                    let i = self.push(Step::Resume(Some(0)));
                    self.label(i, 0)?;
                }
            }
            "end" if self.ends() => drop(self.push(Step::End)),
            "stop" | "beep" if self.ends() => {}
            "redim" => {
                let keep = self.eat("preserve");
                loop {
                    let name = self.ident()?;
                    if !self.known(&name.to_lowercase()) {
                        self.slot(Decl { name: name.clone(), ty: Type::Variant, dims: vec![], new: None });
                    }
                    let mut what = self.name(name)?;
                    while self.eat(".") {
                        what = Ex::Member(Box::new(what), Name::new(&self.ident()?), vec![]);
                    }
                    // a.b(1).c(5): all but the last brackets belong to the place.
                    self.want("(")?;
                    let mut dims = self.bounds()?;
                    while self.eat(".") {
                        what = Ex::Index(Box::new(what), dims.into_iter().map(|d| Arg { name: None, ex: Some(d.1) }).collect());
                        what = Ex::Member(Box::new(what), Name::new(&self.ident()?), vec![]);
                        self.want("(")?;
                        dims = self.bounds()?;
                    }
                    let ty = if self.eat("as") { Some(self.ty()?.0) } else { None };
                    self.push(Step::ReDim { what, dims, ty, keep });
                    if !self.eat(",") {
                        break;
                    }
                }
            }
            "erase" => {
                let mut l = vec![];
                loop {
                    l.push(self.place_ex()?);
                    if !self.eat(",") {
                        break;
                    }
                }
                self.push(Step::Erase(l));
            }
            "mid" | "midb" if self.is("(") => {
                self.at += 1;
                let to = self.place_ex()?;
                self.want(",")?;
                let from = self.expr()?;
                let len = if self.eat(",") { Some(self.expr()?) } else { None };
                self.want(")")?;
                self.want("=")?;
                let v = self.expr()?;
                self.push(Step::Mid(to, from, len, v));
            }
            "open" => {
                let path = self.expr()?;
                self.want("for")?;
                let mode = match &self.ident()?.to_lowercase()[..] { "input" => 'r', "output" => 'w', "append" => 'a', "binary" => 'b', _ => 'x' };
                if self.eat("access") {
                    while !self.is("as") {
                        self.at += 1;
                    }
                }
                while !self.eat("as") {
                    if *self.peek() == Tok::End {
                        return self.err("expected As");
                    }
                    self.at += 1;
                }
                self.eat("#");
                let id = self.expr()?;
                self.push(if matches!(mode, 'b' | 'x') { Step::Bad("binary and random files are not supported".into()) } else { Step::Open { path, mode, id } });
            }
            "close" | "reset" => {
                let mut l = vec![];
                while !self.ends() {
                    self.eat("#");
                    l.push(self.expr()?);
                    self.eat(",");
                }
                self.push(Step::Close(l));
            }
            "print" | "write" if self.is("#") => {
                self.at += 1;
                let id = self.expr()?;
                self.want(",").ok();
                let items = self.items()?;
                self.push(Step::Print { id, items, quote: word == "write" });
            }
            "line" | "input" if self.is("input") || self.is("#") => {
                let line = self.eat("input");
                self.want("#")?;
                let id = self.expr()?;
                self.want(",")?;
                let mut into = vec![];
                loop {
                    into.push(self.place_ex()?);
                    if !self.eat(",") {
                        break;
                    }
                }
                self.push(Step::Input { id, into, line });
            }
            "debug" if self.is(".") => {
                self.at += 1;
                let what = self.ident()?;
                if what.eq_ignore_ascii_case("print") {
                    let items = self.items()?;
                    self.push(Step::Print { id: Ex::Lit(Val::Missing), items, quote: false });
                } else {
                    // Debug.Assert stops in the editor and does nothing elsewhere.
                    self.expr()?;
                }
            }
            "lset" | "rset" | "get" | "put" | "seek" | "lock" | "unlock" | "width" | "raiseevent" if !self.is("(") => {
                self.skip_line();
                if word != "raiseevent" {
                    self.push(Step::Bad(format!("{first} is not supported")));
                }
            }
            "name" => {
                let a = self.expr()?;
                self.want("as")?;
                let b = self.expr()?;
                let arg = |e| Arg { name: None, ex: Some(e) };
                self.push(Step::Do(Ex::Func(func("name as").unwrap(), "name".into(), vec![arg(a), arg(b)])));
            }
            _ => {
                self.at -= 1;
                return self.assign_or_call();
            }
        }
        Ok(())
    }
    /// Statements on the rest of the line.
    fn one_line(&mut self) -> R<()> {
        while *self.peek() != Tok::End && !self.is("else") {
            // Then 100 jumps to a line number.
            if matches!(self.peek(), Tok::Lit(_)) {
                let i = self.push(Step::Jump(0));
                self.label(i, 0)?;
            } else if !self.eat(":") {
                self.statement()?;
                if !self.ends() {
                    return self.err(format!("did not expect {}", self.shown()));
                }
            }
        }
        // A trailing End If on one line is fine.
        if self.is("else") || !self.is_at(self.at, "end") {
            return Ok(());
        }
        Ok(())
    }
    fn looped(&mut self, kind: char, _top: usize, ends: &[&[&str]]) -> R<()> {
        self.outs.push((kind, vec![]));
        self.block(ends)
    }
    fn bounds(&mut self) -> R<Vec<(Option<Ex>, Ex)>> {
        let mut o = vec![];
        while !self.eat(")") {
            let a = self.expr()?;
            o.push(if self.eat("to") { (Some(a), self.expr()?) } else { (Some(Ex::Lit(Val::Long(self.base))), a) });
            self.eat(",");
        }
        Ok(o)
    }
    /// What Print writes: values with ; or , after them.
    fn items(&mut self) -> R<Vec<(Ex, char)>> {
        let mut o = vec![];
        while !self.ends() {
            if self.is(";") || self.is(",") {
                let c = if self.eat(";") { ';' } else { self.at += 1; ',' };
                o.push((Ex::Lit("".into()), c));
                continue;
            }
            let e = self.expr()?;
            let c = if self.eat(";") { ';' } else if self.eat(",") { ',' } else if self.ends() { '\n' } else { ';' };
            o.push((e, c));
        }
        Ok(o)
    }

    fn assign_or_call(&mut self) -> R<()> {
        let from = self.at;
        let mut e = self.place_ex()?;
        if self.eat("=") {
            let v = self.expr()?;
            self.push(Step::Let(e, v));
            return Ok(());
        }
        // Foo (a), b: the brackets are only around the first argument.
        if !self.ends() && (self.is(",") || matches!(self.peek(), Tok::Sym(s) if compare(s).is_some() || "+-*/&^\\".contains(s))) {
            self.at = from;
            e = self.path(true)?;
        }
        if !self.ends() {
            let args = self.args("")?;
            match &mut e {
                Ex::Call(_, a) | Ex::Func(_, _, a) | Ex::Host(_, a) | Ex::Member(_, _, a) if a.is_empty() => *a = args,
                _ => e = Ex::Index(Box::new(e), args),
            }
        }
        self.push(Step::Do(e));
        Ok(())
    }

    /// Something that can be assigned to or called.
    fn place_ex(&mut self) -> R<Ex> {
        self.path(false)
    }
    /// A name with its members and brackets. `bare` stops before a bracket that has a blank in front.
    fn path(&mut self, bare: bool) -> R<Ex> {
        let mut e = if self.is(".") || self.is("!") {
            match self.withs.last() {
                Some(&w) => Ex::With(w),
                None => return self.err("a leading . needs a With block"),
            }
        } else {
            match self.next() {
                Tok::Id(s) => self.name(s)?,
                Tok::Bracket(s) => Ex::Host(Name::new("evaluate"), vec![Arg { name: None, ex: Some(Ex::Lit((&*s).into())) }]),
                _ => {
                    self.at -= 1;
                    return self.err(format!("did not expect {}", self.shown()));
                }
            }
        };
        loop {
            if self.is("(") && !(bare && self.t[self.at].gap) {
                self.at += 1;
                let args = self.args(")")?;
                e = match e {
                    Ex::Call(i, a) if a.is_empty() && !(args.is_empty() || self.p.procs.get(i).is_some_and(|p| p.params.is_empty())) => Ex::Call(i, args),
                    Ex::Call(i, a) if args.is_empty() => Ex::Call(i, a),
                    Ex::Func(f, n, a) if a.is_empty() => Ex::Func(f, n, args),
                    Ex::Host(n, a) if a.is_empty() && !args.is_empty() => Ex::Host(n, args),
                    Ex::Member(b, n, a) if a.is_empty() && !args.is_empty() => Ex::Member(b, n, args),
                    Ex::Host(..) | Ex::Member(..) if args.is_empty() => e,
                    e => Ex::Index(Box::new(e), args),
                };
            } else if bare && self.is(".") && self.t[self.at].gap && !self.withs.is_empty() {
                // An argument that starts with a dot: list.Add .Name
                return Ok(e);
            } else if self.eat(".") {
                let n = Name::new(&self.ident()?);
                e = self.member(e, n)?;
            } else if self.is("!") && matches!(self.t.get(self.at + 1), Some(Token { t: Tok::Id(_) | Tok::Bracket(_), .. })) {
                self.at += 1;
                let k = self.ident()?;
                e = Ex::Index(Box::new(e), vec![Arg { name: None, ex: Some(Ex::Lit((&*k).into())) }]);
            } else {
                return Ok(e);
            }
        }
    }
    /// Module1.Name, VBA.Left and Enum.Name are known now; the rest is looked up when it runs.
    fn member(&mut self, e: Ex, n: Name) -> R<Ex> {
        if let Ex::Lit(Val::Missing) = &e {
            // What stands before the dot was a module or a library; `name` left its text behind.
            let left = match &self.t[self.at - 3].t { Tok::Id(s) => s.to_lowercase(), _ => String::new() };
            if let Some(v) = self.enums.get(&left).and_then(|e| e.get(&*n.s)) {
                return Ok(Ex::Lit(v.clone()));
            }
            if let Some(u) = self.p.units.iter().position(|u| u.name.eq_ignore_ascii_case(&left)) {
                return match self.own[u].names.get(&*n.s) {
                    Some(m) => Ok(mean(m)),
                    None => self.err(format!("{left} has no {}", n.s)),
                };
            }
            if left.starts_with("xl") || left.starts_with("vb") || left == "vba" || left == "excel" || left == "office" {
                return self.outer(n);
            }
        }
        if n.n == N::other && !self.p.units.iter().any(|u| u.procs.contains_key(&*n.s) || u.fields.iter().any(|f| f.name.eq_ignore_ascii_case(&n.s))) && !self.p.recs.iter().any(|r| r.names.contains(&n.s)) {
            let at = (self.p.units[self.unit].name.clone(), self.line(), format!(".{}", n.s));
            if !self.p.unknown.contains(&at) {
                self.p.unknown.push(at);
            }
        }
        Ok(Ex::Member(Box::new(e), n, vec![]))
    }
    fn known(&self, k: &str) -> bool {
        self.local.contains_key(k) || self.own.get(self.unit).is_some_and(|s| s.names.contains_key(k)) || self.all.names.contains_key(k)
    }
    fn name(&mut self, s: Rc<str>) -> R<Ex> {
        let k = s.to_lowercase();
        // Inside a function its own name with brackets is a call.
        let hit = self.local.get(&k).or_else(|| self.own.get(self.unit)?.names.get(&k)).or_else(|| self.all.names.get(&k));
        if let Some(m) = hit {
            if self.is("(")
                && let (Meaning::Var(Var::Local(i)), Some(Meaning::Proc(p))) = (m, self.own.get(self.unit).and_then(|o| o.names.get(&k)))
                && !matches!(self.locals[*i].ty, Type::Arr(_))
            {
                return Ok(Ex::Call(*p, vec![]));
            }
            return Ok(mean(m));
        }
        if k == "me" {
            return Ok(match self.p.units[self.unit].kind {
                Some(Kind::Document) => Ex::Doc(self.p.units[self.unit].name.to_lowercase().into()),
                _ => Ex::Me,
            });
        }
        let unit = self.p.units.iter().find(|u| u.name.eq_ignore_ascii_case(&k)).map(|u| u.kind);
        if unit == Some(Some(Kind::Document)) || k == "thisworkbook" {
            return Ok(Ex::Doc(k.into()));
        }
        if self.is(".") && (unit.is_some() || self.enums.contains_key(&k) || ["vba", "excel", "office"].contains(&&k[..]) || (k.starts_with("xl") || k.starts_with("vb")) && constant(&k).is_none()) {
            return Ok(Ex::Lit(Val::Missing));
        }
        self.outer(Name::new(&k))
    }
    /// Names that come with VBA and Excel; else a variable that nobody declared.
    fn outer(&mut self, n: Name) -> R<Ex> {
        if let Some(v) = constant(&n.s) {
            return Ok(Ex::Lit(v));
        }
        if let Some(f) = func(&n.s) {
            return Ok(Ex::Func(f, n.s, vec![]));
        }
        if self.declared.contains(&n.s.to_string()) {
            let e = Ex::Func(func("declared").unwrap(), n.s.clone(), vec![Arg { name: None, ex: Some(Ex::Lit((&*n.s).into())) }]);
            if self.is("(") {
                self.at += 1;
                self.args(")")?;
            }
            return Ok(e);
        }
        const HOST: &str = " range cells rows columns activesheet activeworkbook activecell selection worksheets sheets workbooks application worksheetfunction evaluate intersect union names err debug calculate run thisworkbook activewindow charts inputbox ";
        if HOST.contains(&format!(" {} ", n.s)) {
            let sheet = self.p.units[self.unit].kind == Some(Kind::Document) && !self.p.units[self.unit].name.eq_ignore_ascii_case("thisworkbook");
            // In the module of a sheet these mean that sheet.
            if sheet && matches!(&*n.s, "range" | "cells" | "rows" | "columns") {
                return Ok(Ex::Member(Box::new(Ex::Doc(self.p.units[self.unit].name.to_lowercase().into())), n, vec![]));
            }
            return Ok(Ex::Host(n, vec![]));
        }
        if self.explicit {
            return self.err(format!("{} is not declared", n.s));
        }
        // Without Option Explicit any name is a variable, unless it is called.
        if self.is("(") || self.locals.is_empty() && self.steps.is_empty() && self.lines.is_empty() && self.places == 0 && self.own.get(self.unit).is_none() {
            return self.err(format!("there is no {}", n.s));
        }
        let i = self.slot(Decl { name: n.s.clone(), ty: Type::Variant, dims: vec![], new: None });
        Ok(Ex::Var(Var::Local(i)))
    }

    fn args(&mut self, close: &str) -> R<Vec<Arg>> {
        let mut o = vec![];
        let done = |s: &Self| if close.is_empty() { s.ends() } else { s.is(close) };
        while !done(self) {
            if self.is(",") {
                self.at += 1;
                o.push(Arg { name: None, ex: None });
                continue;
            }
            self.eat("byval");
            let mut name = None;
            if let (Tok::Id(s), true) = (self.peek().clone(), self.is_at(self.at + 1, ":=")) {
                name = Some(Name::new(&s));
                self.at += 2;
            }
            if self.eat("addressof") {
                self.at += 1;
                o.push(Arg { name, ex: Some(Ex::Lit(Val::Long(0))) });
            } else {
                o.push(Arg { name, ex: Some(self.expr()?) });
            }
            if !self.eat(",") {
                if !done(self) {
                    return self.err(format!("expected a comma, found {}", self.shown()));
                }
                break;
            }
        }
        if !close.is_empty() {
            self.at += 1;
        }
        Ok(o)
    }

    fn expr(&mut self) -> R<Ex> {
        self.level(0)
    }
    /// Operators from the loosest to the tightest.
    fn level(&mut self, l: usize) -> R<Ex> {
        const OPS: [&[(&str, Math)]; 6] = [&[("imp", Math::Imp)], &[("eqv", Math::Eqv)], &[("xor", Math::Xor)], &[("or", Math::Or)], &[("and", Math::And)], &[]];
        const TIGHT: [&[(&str, Math)]; 5] = [&[("&", Math::Join)], &[("+", Math::Add), ("-", Math::Sub)], &[("mod", Math::Mod)], &[("\\", Math::IntDiv)], &[("*", Math::Mul), ("/", Math::Div)]];
        if l == 5 {
            if self.eat("not") {
                return Ok(Ex::Not(Box::new(self.level(5)?)));
            }
            return self.level(6);
        }
        if l == 12 {
            return self.unary();
        }
        let mut a = self.level(l + 1)?;
        loop {
            let op = if l == 6 {
                match self.peek() {
                    Tok::Sym(s) => compare(s),
                    Tok::Id(s) if s.eq_ignore_ascii_case("like") => Some(Math::Like),
                    Tok::Id(s) if s.eq_ignore_ascii_case("is") => Some(Math::Is),
                    _ => None,
                }
            } else {
                let t = if l < 6 { OPS[l] } else { TIGHT[l - 7] };
                t.iter().find(|o| self.is(o.0)).map(|o| o.1)
            };
            let Some(op) = op else { return Ok(a) };
            self.at += 1;
            let b = self.level(l + 1)?;
            a = Ex::Bin(op, Box::new((a, b)));
            // Constants once, not each time.
            if let Some(v) = fold(&a) {
                a = Ex::Lit(v);
            }
        }
    }
    fn unary(&mut self) -> R<Ex> {
        if self.eat("-") {
            let e = self.unary()?;
            return Ok(match fold(&e).and_then(|v| negate(&v).ok()) {
                Some(v) => Ex::Lit(v),
                None => Ex::Neg(Box::new(e)),
            });
        }
        if self.eat("+") {
            return self.unary();
        }
        let a = self.atom()?;
        if !self.is("^") {
            return Ok(a);
        }
        let mut a = a;
        while self.eat("^") {
            let b = if self.eat("-") { Ex::Neg(Box::new(self.atom()?)) } else { self.atom()? };
            a = Ex::Bin(Math::Pow, Box::new((a, b)));
        }
        Ok(a)
    }
    fn atom(&mut self) -> R<Ex> {
        if let Tok::Lit(l) = self.peek().clone() {
            self.at += 1;
            return Ok(Ex::Lit(l.0));
        }
        if self.eat("(") {
            let e = self.expr()?;
            self.want(")")?;
            let mut e = Ex::Paren(Box::new(e));
            while self.eat(".") {
                let n = Name::new(&self.ident()?);
                let a = if self.eat("(") { self.args(")")? } else { vec![] };
                e = Ex::Member(Box::new(e), n, a);
            }
            return Ok(e);
        }
        if self.is("new") {
            self.at += 1;
            let mut n = self.ident()?;
            while self.eat(".") {
                n = self.ident()?;
            }
            return Ok(Ex::New(n.to_lowercase().into()));
        }
        if self.is("typeof") {
            self.at += 1;
            let e = self.path(false)?;
            self.want("is")?;
            let mut n = self.ident()?;
            while self.eat(".") {
                n = self.ident()?;
            }
            return Ok(Ex::TypeOf(Box::new(e), n.to_lowercase().into()));
        }
        if self.is("not") {
            return self.level(5);
        }
        self.path(false)
    }
}

fn mean(m: &Meaning) -> Ex {
    match m {
        Meaning::Var(v) => Ex::Var(*v),
        Meaning::Const(v) => Ex::Lit(v.clone()),
        Meaning::Proc(i) => Ex::Call(*i, vec![]),
    }
}
/// Until x: true for any number but 0.
fn as_bool(e: Ex) -> Ex {
    match e {
        Ex::Bin(Math::Eq | Math::Ne | Math::Lt | Math::Le | Math::Gt | Math::Ge | Math::Is | Math::Like, _) => e,
        e => Ex::Func(func("cbool").unwrap(), "cbool".into(), vec![Arg { name: None, ex: Some(e) }]),
    }
}
fn compare(s: &str) -> Option<Math> {
    Some(match s {
        "=" => Math::Eq,
        "<>" => Math::Ne,
        "<" => Math::Lt,
        "<=" => Math::Le,
        ">" => Math::Gt,
        ">=" => Math::Ge,
        _ => return None,
    })
}
/// The value of an expression made of constants.
fn fold(e: &Ex) -> Option<Val> {
    match e {
        Ex::Lit(Val::Missing) => None,
        Ex::Lit(v) => Some(v.clone()),
        Ex::Paren(e) => fold(e),
        Ex::Neg(e) => negate(&fold(e)?).ok(),
        Ex::Not(e) => not(&fold(e)?).ok(),
        Ex::Bin(op, b) if *op != Math::Is => binary(*op, &fold(&b.0)?, &fold(&b.1)?, false).ok(),
        // Consts may use Chr and RGB.
        Ex::Func(_, n, a) if matches!(&**n, "chr" | "rgb" | "chrw" | "cdate" | "dateserial") => crate::run::constant(n, &a.iter().map(|a| fold(a.ex.as_ref()?)).collect::<Option<Vec<_>>>()?),
        _ => None,
    }
}
