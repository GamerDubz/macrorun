//! Runs the steps of a macro: variables, calls, errors, loops and objects.

use crate::book::{Area, World};
use crate::calc::{self, At, X};
use crate::excel;
use crate::names::N;
use crate::ole::Kind;
use crate::parse::{Arg, Case, Decl, Ex, Handler, Name, Proc, Program, Sort, Step, Var};
use crate::value::{self, Array, Fault, Op, Res, Type, Val, binary, fail, fault, say};
pub use crate::vba::{Func, constant, func};
use std::cell::RefCell;
use std::collections::HashMap;
use std::rc::Rc;

pub type Slot = Rc<RefCell<Val>>;

#[derive(Debug, PartialEq, Clone)]
pub struct Rng {
    pub sheet: usize,
    pub areas: Vec<Area>,
    /// c cells, r whole rows, k whole columns: what For Each and Count go by.
    pub by: char,
}
pub struct Inst {
    pub unit: usize,
    pub fields: Vec<Slot>,
}
/// A Collection, and lists that act like one.
#[derive(Default)]
pub struct Coll {
    pub items: Vec<(Option<String>, Val)>,
    pub kind: &'static str,
    pub base: i32,
}
#[derive(Default)]
pub struct Dict {
    pub items: Vec<Option<(Val, Val)>>,
    index: HashMap<String, usize>,
    pub fold: bool,
}
impl Dict {
    fn key(&self, k: &Val) -> Res<String> {
        Ok(match k {
            Val::Str(s) if self.fold => format!("s{}", s.to_lowercase()),
            Val::Str(s) => format!("s{s}"),
            Val::Obj(o) => format!("o{:?}", o.id()),
            Val::Empty => "e".into(),
            Val::Arr(_) | Val::Rec(_) => return fail(13),
            Val::Err(e) => format!("x{e}"),
            Val::Null => "null".into(),
            v => format!("n{}", v.num()? + 0.0),
        })
    }
    pub fn at(&self, k: &Val) -> Res<Option<usize>> {
        Ok(self.index.get(&self.key(k)?).copied())
    }
    pub fn set(&mut self, k: Val, v: Val) -> Res<()> {
        let key = self.key(&k)?;
        match self.index.get(&key) {
            Some(i) => self.items[*i].as_mut().unwrap().1 = v,
            None => {
                self.index.insert(key, self.items.len());
                self.items.push(Some((k, v)));
            }
        }
        Ok(())
    }
    pub fn remove(&mut self, k: &Val) -> Res<bool> {
        let hit = self.index.remove(&self.key(k)?);
        if let Some(i) = hit {
            self.items[i] = None;
        }
        // Many holes slow it down.
        if self.items.len() > 32 && self.index.len() * 2 < self.items.len() {
            self.items.retain(|i| i.is_some());
            self.index = self.items.iter().enumerate().map(|(i, x)| Ok((self.key(&x.as_ref().unwrap().0)?, i))).collect::<Res<_>>()?;
        }
        Ok(hit.is_some())
    }
    pub fn is_empty(&self) -> bool {
        self.items.is_empty()
    }
    pub fn len(&self) -> usize {
        self.index.len()
    }
    pub fn clear(&mut self) {
        self.items.clear();
        self.index.clear();
    }
}

#[derive(Clone)]
pub enum Obj {
    Nothing,
    App,
    WsFn,
    Err,
    Books,
    Book(usize),
    Sheets(usize),
    Sheet(usize),
    Range(Rc<Rng>),
    Areas(Rc<Rng>),
    Font(Rc<Rng>),
    Fill(Rc<Rng>),
    Borders(Rc<Rng>),
    /// One side of the borders, by its xl number.
    Border(Rc<Rng>, i32),
    Valid(Rc<Rng>),
    Names(usize),
    Name(usize, Rc<str>),
    Tables(usize),
    /// Sheet and table; then what of it: t itself, r rows, c columns; then one of them.
    Table(usize, usize, char, Option<u32>),
    Sort(usize),
    Fields(usize),
    Filter(usize),
    /// Takes any setting and does nothing, such as PageSetup.
    Quiet(&'static str),
    Inst(Rc<Inst>),
    Coll(Rc<RefCell<Coll>>),
    Dict(Rc<RefCell<Dict>>),
    Regex(Rc<RefCell<crate::vba::Regex>>),
    Fso,
    /// An open text file, by number.
    Stream(i32),
}
impl std::fmt::Debug for Obj {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "{}", self.name())
    }
}
impl Obj {
    pub fn name(&self) -> String {
        match self {
            Obj::Nothing => "Nothing",
            Obj::App => "Application",
            Obj::WsFn => "WorksheetFunction",
            Obj::Err => "ErrObject",
            Obj::Books => "Workbooks",
            Obj::Book(_) => "Workbook",
            Obj::Sheets(_) => "Sheets",
            Obj::Sheet(_) => "Worksheet",
            Obj::Range(_) => "Range",
            Obj::Areas(_) => "Areas",
            Obj::Font(_) => "Font",
            Obj::Fill(_) => "Interior",
            Obj::Borders(_) => "Borders",
            Obj::Border(..) => "Border",
            Obj::Valid(_) => "Validation",
            Obj::Names(_) => "Names",
            Obj::Name(..) => "Name",
            Obj::Tables(_) => "ListObjects",
            Obj::Table(_, _, 't', _) => "ListObject",
            Obj::Table(_, _, 'r', Some(_)) => "ListRow",
            Obj::Table(_, _, 'r', _) => "ListRows",
            Obj::Table(_, _, _, Some(_)) => "ListColumn",
            Obj::Table(..) => "ListColumns",
            Obj::Sort(_) => "Sort",
            Obj::Fields(_) => "SortFields",
            Obj::Filter(_) => "AutoFilter",
            Obj::Quiet(n) => n,
            Obj::Inst(_) => "Object",
            Obj::Coll(c) => c.borrow().kind,
            Obj::Dict(_) => "Dictionary",
            Obj::Regex(_) => "RegExp",
            Obj::Fso => "FileSystemObject",
            Obj::Stream(_) => "TextStream",
        }
        .into()
    }
    /// Tells objects apart, for Is and as keys.
    pub fn id(&self) -> (String, usize, usize) {
        let n = self.name();
        match self {
            Obj::Inst(i) => (n, Rc::as_ptr(i) as usize, 0),
            Obj::Coll(i) => (n, Rc::as_ptr(i) as usize, 0),
            Obj::Dict(i) => (n, Rc::as_ptr(i) as usize, 0),
            Obj::Regex(i) => (n, Rc::as_ptr(i) as usize, 0),
            Obj::Range(i) | Obj::Font(i) | Obj::Fill(i) | Obj::Borders(i) | Obj::Areas(i) | Obj::Valid(i) => (n, Rc::as_ptr(i) as usize, 0),
            Obj::Border(i, s) => (n, Rc::as_ptr(i) as usize, *s as usize),
            Obj::Book(i) | Obj::Sheets(i) | Obj::Sheet(i) | Obj::Names(i) | Obj::Tables(i) | Obj::Sort(i) | Obj::Fields(i) | Obj::Filter(i) => (n, *i, 0),
            Obj::Table(s, t, _, k) => (n, s * 1000 + t, k.map_or(0, |k| k as usize + 1)),
            Obj::Name(b, s) => (format!("{n}{s}"), *b, 0),
            Obj::Stream(i) => (n, *i as usize, 0),
            _ => (n, 0, 0),
        }
    }
}

/// Arguments of a member, worked out.
#[derive(Default, Debug, Clone)]
pub struct Args {
    pub v: Vec<Val>,
    pub named: Vec<(Rc<str>, Val)>,
}
impl Args {
    pub fn of(v: Vec<Val>) -> Args {
        Args { v, named: vec![] }
    }
    /// By place or by name.
    pub fn get(&self, i: usize, name: &str) -> Option<&Val> {
        self.named.iter().find(|n| *n.0 == *name).map(|n| &n.1).or(self.v.get(i)).filter(|v| !matches!(v, Val::Missing))
    }
    pub fn need(&self, i: usize, name: &str) -> Res<&Val> {
        self.get(i, name).ok_or_else(|| fault(449))
    }
    pub fn long(&self, i: usize, name: &str, or: i32) -> Res<i32> {
        self.get(i, name).map_or(Ok(or), |v| v.long())
    }
    pub fn is_empty(&self) -> bool {
        self.v.is_empty() && self.named.is_empty()
    }
}

#[derive(Clone)]
enum Seg {
    At(Vec<Val>),
    Field(Rc<str>),
}
/// Something that has a place: a variable or a part of one, a property, or just a value.
#[derive(Clone)]
enum Lv {
    Slot(Slot, Vec<Seg>),
    /// A public variable of a class.
    Field(Slot, Type),
    Prop(Obj, Name, Args),
    Val(Val),
}
enum Iter {
    List(std::vec::IntoIter<Val>),
    Cells(Rc<Rng>, usize, u64),
    Coll(Rc<RefCell<Coll>>, usize),
}
enum Place {
    None,
    For { to: f64, step: f64, by: Val },
    Each(Iter),
    With(Lv),
    Select(Val),
}
struct Frame {
    p: Rc<Proc>,
    vars: Vec<Slot>,
    places: Vec<Place>,
    me: Option<Rc<Inst>>,
    handler: Handler,
    /// The step that failed, while its handler runs.
    failed: Option<usize>,
    subs: Vec<usize>,
}
pub struct OpenFile {
    pub mode: char,
    pub path: std::path::PathBuf,
    pub buf: Vec<u8>,
    pub at: usize,
}

pub struct Vm {
    pub w: World,
    pub prog: Rc<Program>,
    globals: Vec<Slot>,
    /// The workbook that holds the macros.
    pub home: usize,
    pub book: usize,
    pub err: (i32, String, String),
    /// Where an error that nobody handled came from: module and line.
    pub trace: Option<(String, u32)>,
    pub out: Vec<String>,
    /// Prints at once instead of keeping it.
    pub live: bool,
    pub notes: Vec<String>,
    /// Answers for InputBox, in turn.
    pub answers: std::collections::VecDeque<String>,
    pub files: HashMap<i32, OpenFile>,
    /// The only folder that files may be read from and written to.
    pub dir: Option<std::path::PathBuf>,
    /// What became of the files there.
    pub disk: crate::files::Files,
    pub ui: excel::Ui,
    pub deep: (usize, u32, u32),
    /// The state of the workbook for which the results that fill several cells are in place.
    pub settled: u64,
    pub resized: bool,
    steps: u64,
    /// Steps after which it stops.
    pub limit: u64,
    #[cfg(not(target_arch = "wasm32"))]
    pub until: Option<std::time::Instant>,
    depth: u32,
    seed: u32,
    /// The time does not move while formulas are worked out.
    pub clock: Option<f64>,
    /// Results that Print has not ended with a new line yet.
    line: String,
    events: u32,
}
/// How deep procedures may call each other.
const DEEPEST: u32 = if cfg!(target_arch = "wasm32") { 120 } else { 3000 };
const END: i32 = -1;
const STOP: i32 = -2;

impl Vm {
    pub fn new(w: World, home: usize, prog: Program) -> Vm {
        let globals = prog.globals.iter().map(|d| Rc::new(RefCell::new(zero(d, &prog)))).collect();
        Vm {
            w,
            prog: Rc::new(prog),
            globals,
            home,
            book: home,
            err: Default::default(),
            trace: None,
            out: vec![],
            live: false,
            notes: vec![],
            answers: Default::default(),
            files: HashMap::new(),
            dir: None,
            disk: Default::default(),
            ui: Default::default(),
            deep: (0, 0, 0),
            settled: 0,
            resized: false,
            steps: 0,
            limit: u64::MAX,
            #[cfg(not(target_arch = "wasm32"))]
            until: None,
            depth: 0, seed: 0x50000, clock: None, line: String::new(), events: 0,
        }
    }
    pub fn note(&mut self, s: String) {
        if self.notes.len() < 50 && !self.notes.contains(&s) {
            self.notes.push(s);
        }
    }
    pub fn print(&mut self, s: &str) {
        self.line += s;
        while let Some(i) = self.line.find('\n') {
            let l: String = self.line.drain(..=i).collect();
            let l = l.trim_end_matches(['\n', '\r']).trim_end().to_string();
            if self.live { println!("{l}") } else { self.out.push(l) }
        }
    }
    pub fn now(&self) -> f64 {
        self.clock.unwrap_or_else(crate::format::now)
    }
    /// The generator of VBA: the same numbers after the same Rnd(-1).
    pub fn random(&mut self) -> f64 {
        self.seed = self.seed.wrapping_mul(0x43FD43FD).wrapping_add(0xC39EC3) & 0xFFFFFF;
        self.seed as f64 / 16777216.0
    }
    pub fn rnd(&mut self, n: Option<f64>) -> f64 {
        match n {
            Some(n) if n < 0.0 => {
                let b = (n as f32).to_bits();
                self.seed = b.wrapping_add(b >> 24) & 0xFFFFFF;
                self.random()
            }
            Some(0.0) => self.seed as f64 / 16777216.0,
            _ => self.random(),
        }
    }
    pub fn randomize(&mut self, n: f64) {
        let b = n.to_bits();
        let x = (b >> 32) as u32;
        self.seed = self.seed & 0xFF | ((x >> 16 ^ x) & 0xFFFF) << 8;
    }
    /// Counts what is done, and stops a macro that takes too long.
    pub fn tick(&mut self) -> Res<()> {
        self.steps += 1;
        if self.steps > self.limit {
            return say(STOP, "stopped: the macro takes too long");
        }
        #[cfg(not(target_arch = "wasm32"))]
        if self.steps & 0x3FFF == 0 && self.until.is_some_and(|t| std::time::Instant::now() > t) {
            return say(STOP, "stopped: the macro takes too long");
        }
        Ok(())
    }

    /// Runs a macro by its name.
    pub fn start(&mut self, name: &str, args: Vec<Val>) -> Res<Val> {
        let Some(i) = self.prog.find(name) else { return say(1004, format!("there is no macro called {name}")) };
        let r = self.call_vals(i, args, None);
        if !self.line.is_empty() {
            self.print("\n");
        }
        let ids: Vec<i32> = self.files.keys().copied().collect();
        for i in ids {
            crate::vba::close(self, i)?;
        }
        match r {
            Err(e) if e.0.0 == END => Ok(Val::Empty),
            r => r,
        }
    }
    pub fn call_vals(&mut self, i: usize, args: Vec<Val>, me: Option<Rc<Inst>>) -> Res<Val> {
        let p = self.prog.procs[i].clone();
        if args.len() > p.params.len() && !p.params.last().is_some_and(|p| p.rest) {
            return fail(450);
        }
        let mut it = args.into_iter();
        let mut slots = vec![];
        for q in &p.params {
            let v = if q.rest { Val::array(it.by_ref().collect(), 0) } else { it.next().unwrap_or(Val::Missing) };
            slots.push(Rc::new(RefCell::new(self.param(q, v)?)));
        }
        self.run(p, slots, me)
    }
    fn param(&mut self, q: &crate::parse::Param, v: Val) -> Res<Val> {
        if q.rest {
            return Ok(v);
        }
        if let Val::Missing = v {
            return match &q.default {
                Some(d) => d.clone().to(&q.decl.ty),
                None if !q.optional => fail(449),
                None if q.decl.ty == Type::Variant => Ok(Val::Missing),
                None => Ok(q.decl.ty.zero(&self.prog.recs)),
            };
        }
        self.convert(v, &q.decl.ty)
    }
    /// For formulas that use a function of the workbook.
    pub fn udf(&mut self, name: &str, at: At, args: Vec<X>) -> Option<Result<Val, i32>> {
        let u = self.prog.units.iter().find(|u| u.kind == Some(Kind::Module) && u.procs.contains_key(name))?;
        let i = u.procs[name][0];
        let mut l = vec![];
        for a in args {
            l.push(match calc::to_val(self, &at, a, true) { Ok(v) => v, Err(e) => return Some(Err(e)) });
        }
        let was = self.book;
        let r = self.call_vals(i, l, None).and_then(|v| self.plain(v));
        self.book = was;
        Some(r.map_err(|e| if e.0.0 == STOP { calc::UNKNOWN } else { calc::VALUE }))
    }

    /// The value behind an object, as an expression uses it.
    pub fn plain(&mut self, v: Val) -> Res<Val> {
        match v {
            Val::Obj(Obj::Nothing) => fail(91),
            Val::Obj(o) => {
                let v = excel::default(self, &o)?;
                self.plain(v)
            }
            v => Ok(v),
        }
    }
    fn convert(&mut self, v: Val, t: &Type) -> Res<Val> {
        let v = if matches!(v, Val::Obj(_)) && !matches!(t, Type::Variant | Type::Obj) { self.plain(v)? } else { v };
        v.to(t)
    }

    fn run(&mut self, p: Rc<Proc>, mut vars: Vec<Slot>, me: Option<Rc<Inst>>) -> Res<Val> {
        if self.depth >= DEEPEST {
            return fail(28);
        }
        for d in &p.locals[vars.len()..] {
            vars.push(Rc::new(RefCell::new(zero(d, &self.prog))));
        }
        let mut f = Frame { places: (0..p.places).map(|_| Place::None).collect(), vars, me, handler: Handler::None, failed: None, subs: vec![], p };
        self.depth += 1;
        let r = self.steps(&mut f);
        self.depth -= 1;
        r?;
        Ok(f.p.ret.map_or(Val::Empty, |i| f.vars[i].borrow().clone()))
    }
    fn steps(&mut self, f: &mut Frame) -> Res<()> {
        let p = f.p.clone();
        let mut pc = 0;
        while let Some(s) = p.steps.get(pc) {
            let here = pc;
            pc += 1;
            let r = match self.tick() { Ok(()) => self.step(f, s, &mut pc), e => e };
            let Err(e) = r else { continue };
            if e.0.0 == END || e.0.0 == STOP {
                return Err(e);
            }
            if e.0.0 == i32::MIN {
                // Exit Sub
                return Ok(());
            }
            let (n, text) = *e.0;
            if f.handler == Handler::None || f.failed.is_some() {
                if self.trace.is_none() {
                    self.trace = Some((self.prog.units[p.module].name.clone(), p.lines[here]));
                }
                return say(n, text);
            }
            self.trace = None;
            if n != self.err.0 || text != self.err.1 {
                self.err.2 = String::new();
            }
            (self.err.0, self.err.1) = (n, text);
            pc = match f.handler {
                Handler::Go(to) => {
                    f.failed = Some(here);
                    to
                }
                _ => here + 1,
            };
        }
        Ok(())
    }

    fn truth(&mut self, f: &mut Frame, e: &Ex) -> Res<bool> {
        match self.value(f, e)? {
            Val::Bool(b) => Ok(b),
            // Null counts as false in an If.
            Val::Null => Ok(false),
            v => v.truth(),
        }
    }
    fn step(&mut self, f: &mut Frame, s: &Step, pc: &mut usize) -> Res<()> {
        match s {
            Step::Let(to, e) => {
                let v = self.value(f, e)?;
                self.assign(f, to, v, false)?;
            }
            Step::Set(to, e) => {
                let v = self.eval(f, e)?;
                if !matches!(v, Val::Obj(_)) {
                    return fail(424);
                }
                self.assign(f, to, v, true)?;
            }
            Step::Do(e) => {
                self.eval(f, e)?;
            }
            Step::If(e, to) => {
                if !self.truth(f, e)? {
                    *pc = *to;
                }
            }
            Step::Jump(to) => *pc = *to,
            Step::For { var, id, from, to, step, out } => {
                let v = self.value(f, from)?;
                let to = self.value(f, to)?.num()?;
                let by = match step { Some(e) => self.value(f, e)?, None => Val::Int(1) };
                let n = by.num()?;
                let ty = self.ty(f, *var);
                let slot = self.slot(f, *var);
                let v = v.to(&ty)?;
                let v = if ty == Type::Variant { binary(Op::Add, &v, &negate_zero(&by), false)? } else { v };
                let at = v.num()?;
                *slot.borrow_mut() = v;
                f.places[*id] = Place::For { to, step: n, by };
                if if n >= 0.0 { at > to } else { at < to } {
                    *pc = *out;
                }
            }
            Step::Next { id, var, top } => {
                let slot = match var { Var::Local(i) => f.vars[*i].clone(), v => self.slot(f, *v) };
                let Place::For { to, step, by } = &f.places[*id] else { return fail(92) };
                let mut v = slot.borrow_mut();
                let n = match &mut *v {
                    Val::Long(n) if step.fract() == 0.0 => {
                        *n = n.checked_add(*step as i32).ok_or_else(|| fault(6))?;
                        *n as f64
                    }
                    x => {
                        let ty = if matches!(x, Val::Empty) { Type::Variant } else { kind(x) };
                        let n = binary(Op::Add, x, by, false)?;
                        *x = if matches!(ty, Type::Int | Type::Byte | Type::Single | Type::Double | Type::Money | Type::Date) { n.to(&ty)? } else { n };
                        x.num()?
                    }
                };
                if if *step >= 0.0 { n <= *to } else { n >= *to } {
                    *pc = *top;
                }
            }
            Step::Each { id, over } => {
                let v = self.eval(f, over)?;
                let it = match v {
                    Val::Arr(a) => Iter::List(a.items.clone().into_iter()),
                    Val::Obj(Obj::Range(r)) => Iter::Cells(r, 0, 0),
                    Val::Obj(Obj::Coll(c)) => Iter::Coll(c, 0),
                    Val::Obj(Obj::Nothing) => return fail(91),
                    Val::Obj(o) => Iter::List(excel::items(self, &o)?.into_iter()),
                    _ => return fail(13),
                };
                f.places[*id] = Place::Each(it);
            }
            Step::EachNext { id, var, out } => {
                let Place::Each(it) = &mut f.places[*id] else { return fail(92) };
                let v = match it {
                    Iter::List(l) => l.next(),
                    Iter::Cells(r, k, i) => {
                        let v = excel::nth(r, *k, *i);
                        match v {
                            Some((v, k2, i2)) => {
                                (*k, *i) = (k2, i2);
                                Some(v)
                            }
                            None => None,
                        }
                    }
                    Iter::Coll(c, i) => {
                        *i += 1;
                        c.borrow().items.get(*i - 1).map(|x| x.1.clone())
                    }
                };
                match v {
                    Some(v) => {
                        let set = matches!(v, Val::Obj(_));
                        self.assign(f, var, v, set)?;
                    }
                    None => *pc = *out,
                }
            }
            Step::With(id, e) => {
                let lv = self.resolve(f, e, false)?;
                let lv = match lv {
                    Lv::Prop(o, n, a) => Lv::Val(excel::get(self, &o, &n, a)?),
                    Lv::Field(s, _) => Lv::Val(s.borrow().clone()),
                    // The object, even if the variable changes meanwhile.
                    Lv::Slot(s, p) => {
                        let o = match peek(&s.borrow(), &p)? { v @ Val::Obj(_) => Some(v.clone()), _ => None };
                        o.map_or(Lv::Slot(s, p), Lv::Val)
                    }
                    l => l,
                };
                f.places[*id] = Place::With(lv);
            }
            Step::Select(id, e) => {
                let v = self.value(f, e)?;
                f.places[*id] = Place::Select(v);
            }
            Step::Case(id, l, out) => {
                let fold = self.prog.fold[f.p.module];
                for c in l {
                    let hit = match c {
                        Case::Is(op, e) => {
                            let b = self.value(f, e)?;
                            let Place::Select(a) = &f.places[*id] else { return fail(5) };
                            matches!(binary(*op, a, &b, fold)?, Val::Bool(true))
                        }
                        Case::To(lo, hi) => {
                            let (lo, hi) = (self.value(f, lo)?, self.value(f, hi)?);
                            let Place::Select(a) = &f.places[*id] else { return fail(5) };
                            matches!((binary(Op::Ge, a, &lo, fold)?, binary(Op::Le, a, &hi, fold)?), (Val::Bool(true), Val::Bool(true)))
                        }
                    };
                    if hit {
                        return Ok(());
                    }
                }
                *pc = *out;
            }
            Step::OnError(h) => {
                f.handler = *h;
                self.err = Default::default();
            }
            Step::Resume(to) => {
                let at = f.failed.take().ok_or_else(|| fault(20))?;
                self.err = Default::default();
                *pc = to.unwrap_or(at);
            }
            Step::ResumeNext => {
                *pc = f.failed.take().ok_or_else(|| fault(20))? + 1;
                self.err = Default::default();
            }
            Step::GoSub(to) => {
                if f.subs.len() > 10_000 {
                    return fail(28);
                }
                f.subs.push(*pc);
                *pc = *to;
            }
            Step::Return => *pc = f.subs.pop().ok_or_else(|| fault(3))?,
            Step::OnGo(e, l, sub) => {
                let n = self.value(f, e)?.long()?;
                if n < 0 {
                    return fail(5);
                }
                if let Some(to) = (n as usize).checked_sub(1).and_then(|i| l.get(i)) {
                    if *sub {
                        f.subs.push(*pc);
                    }
                    *pc = *to;
                }
            }
            Step::Exit => {
                return fail(i32::MIN);
            }
            Step::End => return fail(END),
            Step::ReDim { what, dims, ty, keep } => {
                let mut d = vec![];
                for (a, b) in dims {
                    let lo = match a { Some(a) => self.value(f, a)?.long()?, None => 0 };
                    let hi = self.value(f, b)?.long()?;
                    if hi < lo - 1 {
                        return fail(9);
                    }
                    d.push((lo, hi));
                }
                if d.iter().try_fold(1u64, |a, d| a.checked_mul((d.1 as i64 - d.0 as i64 + 1) as u64)).is_none_or(|n| n > 100_000_000) {
                    return say(7, "Out of memory");
                }
                let prog = self.prog.clone();
                let mut change = |v: &mut Val| -> Res<()> {
                    let old = match v { Val::Arr(a) => Some(a), _ => None };
                    if old.as_ref().is_some_and(|a| a.fixed) {
                        return fail(10);
                    }
                    let t = ty.clone().or(old.as_ref().map(|a| a.ty.clone())).unwrap_or(Type::Variant);
                    match old.filter(|a| *keep && !a.dims.is_empty()) {
                        None => *v = value::array(&d, &t, &prog.recs, false),
                        Some(a) => {
                            // Only the last one may change.
                            let n = d.len();
                            if a.dims.len() != n || a.dims[..n - 1] != d[..n - 1] || a.dims[n - 1].0 != d[n - 1].0 {
                                return fail(9);
                            }
                            let a = Rc::make_mut(a);
                            let size = d.iter().map(|d| (d.1 - d.0 + 1) as usize).product();
                            a.items.resize(size, t.zero(&prog.recs));
                            a.dims = d.clone();
                        }
                    }
                    Ok(())
                };
                match self.resolve(f, what, true)? {
                    Lv::Slot(s, path) => within(&mut s.borrow_mut(), &path, &mut change)?,
                    _ => return fail(13),
                }
            }
            Step::Erase(l) => {
                for e in l {
                    let prog = self.prog.clone();
                    if let Lv::Slot(s, path) = self.resolve(f, e, true)? {
                        within(&mut s.borrow_mut(), &path, &mut |v| {
                            match v {
                                Val::Arr(a) if a.fixed => *v = value::array(&a.dims, &a.ty, &prog.recs, true),
                                Val::Arr(a) => *v = Val::Arr(Rc::new(Array { dims: vec![], items: vec![], ty: a.ty.clone(), fixed: false })),
                                _ => return fail(13),
                            }
                            Ok(())
                        })?;
                    }
                }
            }
            Step::Mid(to, from, len, e) => {
                let new = self.value(f, e)?.text()?;
                let old = self.value(f, to)?.text()?;
                let from = self.value(f, from)?.long()?;
                let n = match len { Some(e) => self.value(f, e)?.long()?, None => i32::MAX };
                let mut c: Vec<char> = old.chars().collect();
                if from < 1 || from as usize > c.len() || n < 0 {
                    return fail(5);
                }
                let at = from as usize - 1;
                new.chars().take(n as usize).enumerate().for_each(|(i, x)| if let Some(c) = c.get_mut(at + i) { *c = x });
                self.assign(f, to, c.into_iter().collect::<String>().into(), false)?;
            }
            Step::Open { path, mode, id } => {
                let path = self.value(f, path)?.text()?;
                let id = self.value(f, id)?.long()?;
                crate::vba::open(self, &path, *mode, id)?;
            }
            Step::Close(l) => {
                if l.is_empty() {
                    let ids: Vec<i32> = self.files.keys().copied().collect();
                    for i in ids {
                        crate::vba::close(self, i)?;
                    }
                }
                for e in l {
                    let i = self.value(f, e)?.long()?;
                    crate::vba::close(self, i)?;
                }
            }
            Step::Print { id, items, quote } => {
                let id = match id { Ex::Lit(Val::Missing) => None, e => Some(self.value(f, e)?.long()?) };
                let mut o = String::new();
                let mut open = false;
                for (i, (e, end)) in items.iter().enumerate() {
                    let v = self.value(f, e)?;
                    if *quote {
                        if i > 0 {
                            o.push(',');
                        }
                        o += &match &v {
                            Val::Str(s) => format!("\"{s}\""),
                            Val::Bool(b) => if *b { "#TRUE#" } else { "#FALSE#" }.into(),
                            Val::Date(n) => format!("#{}#", crate::format::show(&v, if n.fract() == 0.0 { "yyyy-mm-dd" } else if n.floor() == 0.0 { "hh:mm:ss" } else { "yyyy-mm-dd hh:mm:ss" }, false)),
                            Val::Null => "#NULL#".into(),
                            Val::Empty => String::new(),
                            v => v.text()?.to_string(),
                        };
                        continue;
                    }
                    match &v {
                        Val::Null => o += "Null",
                        v if v.is_num() && !matches!(v, Val::Bool(_)) => {
                            let t = v.text()?;
                            o += &format!("{}{t} ", if t.starts_with('-') { "" } else { " " });
                        }
                        v => o += &v.text()?,
                    }
                    if *end == ',' {
                        // The next zone of 14 columns.
                        let n = o.chars().rev().take_while(|c| *c != '\n').count();
                        o += &" ".repeat(14 - n % 14);
                    }
                    open = *end != '\n' && i + 1 == items.len();
                }
                if !open {
                    o += if id.is_some() { "\r\n" } else { "\n" };
                }
                match id {
                    None => self.print(&o),
                    Some(i) => match self.files.get_mut(&i) {
                        Some(x) if x.mode != 'r' => x.buf.extend(crate::vba::bytes(&o)),
                        Some(_) => return say(54, "Bad file mode"),
                        None => return fail(52),
                    },
                }
            }
            Step::Input { id, into, line } => {
                let id = self.value(f, id)?.long()?;
                for e in into {
                    let v = crate::vba::input(self, id, *line)?;
                    self.assign(f, e, v, false)?;
                }
            }
            Step::Bad(t) => return say(445, t.clone()),
        }
        Ok(())
    }

    fn slot(&self, f: &Frame, v: Var) -> Slot {
        match v {
            Var::Local(i) => f.vars[i].clone(),
            Var::Global(i) => self.globals[i].clone(),
            Var::Field(i) => f.me.as_ref().and_then(|m| m.fields.get(i)).cloned().unwrap_or_default(),
        }
    }
    fn decl<'a>(&'a self, f: &'a Frame, v: Var) -> &'a Decl {
        match v {
            Var::Local(i) => &f.p.locals[i],
            Var::Global(i) => &self.prog.globals[i],
            Var::Field(i) => &self.prog.units[f.p.module].fields[i],
        }
    }
    fn ty(&self, f: &Frame, v: Var) -> Type {
        let d = self.decl(f, v);
        if d.dims.is_empty() { d.ty.clone() } else { Type::Arr(Box::new(d.ty.clone())) }
    }
    /// The slot of a variable; As New makes its object now.
    fn ready(&mut self, f: &Frame, v: Var) -> Res<Slot> {
        let s = self.slot(f, v);
        let empty = matches!(&*s.borrow(), Val::Obj(Obj::Nothing));
        if let Some(n) = self.decl(f, v).new.clone().filter(|_| empty) {
            let o = self.create(&n)?;
            *s.borrow_mut() = o;
        }
        Ok(s)
    }

    /// Any value, objects as they are.
    fn eval(&mut self, f: &mut Frame, e: &Ex) -> Res<Val> {
        match e {
            Ex::Lit(v) => Ok(v.clone()),
            Ex::Var(Var::Local(i)) if f.p.locals[*i].new.is_none() => Ok(f.vars[*i].borrow().clone()),
            Ex::Var(v) => Ok(self.ready(f, *v)?.borrow().clone()),
            Ex::Me => f.me.clone().map(|m| Val::Obj(Obj::Inst(m))).ok_or_else(|| fault(91)),
            Ex::Paren(e) => self.value(f, e),
            Ex::Bin(Op::Is, b) => {
                let (a, b) = (self.eval(f, &b.0)?, self.eval(f, &b.1)?);
                match (a, b) {
                    (Val::Obj(a), Val::Obj(b)) => Ok((a.id() == b.id()).into()),
                    _ => fail(424),
                }
            }
            Ex::Bin(op, b) => {
                let x = self.value(f, &b.0)?;
                let y = self.value(f, &b.1)?;
                binary(*op, &x, &y, self.prog.fold[f.p.module])
            }
            Ex::Neg(e) => value::negate(&self.value(f, e)?),
            Ex::Not(e) => value::not(&self.value(f, e)?),
            Ex::Call(i, args) => self.call(f, *i, args, f.me.clone()),
            Ex::Func(n, name, args) => {
                let mut v = Vec::with_capacity(args.len());
                for a in args {
                    v.push(match &a.ex { Some(e) => self.eval(f, e)?, None => Val::Missing });
                }
                // Named arguments: only a few of these functions are called with them.
                if args.iter().any(|a| a.name.is_some()) {
                    let l = args.iter().zip(v).map(|(a, v)| (a.name.as_ref().map(|n| n.s.clone()), v)).collect();
                    v = crate::vba::by_name(name, l)?;
                }
                crate::vba::call(self, *n, name, v)
            }
            Ex::Host(n, args) => {
                let a = self.args(f, args)?;
                excel::host(self, n, a)
            }
            Ex::Doc(n) => excel::doc(self, n),
            Ex::New(n) => self.create(n),
            Ex::TypeOf(e, n) => {
                let v = self.eval(f, e)?;
                let Val::Obj(o) = v else { return fail(424) };
                let name = match &o { Obj::Inst(i) => self.prog.units[i.unit].name.to_lowercase(), o => o.name().to_lowercase() };
                Ok((name == **n || **n == *"object" && !matches!(o, Obj::Nothing)).into())
            }
            Ex::Index(b, args) => {
                // Elements of an array in a variable are the common case.
                if let Ex::Var(Var::Local(i)) = &**b
                    && let [Arg { ex: Some(a), .. }] = &args[..]
                {
                    let k = self.value(f, a)?;
                    if let Val::Arr(a) = &*f.vars[*i].borrow() {
                        return Ok(a.items[a.at(std::slice::from_ref(&k))?].clone());
                    }
                }
                let l = self.resolve(f, e, false)?;
                self.load(l)
            }
            Ex::Member(..) | Ex::With(_) => {
                let l = self.resolve(f, e, false)?;
                self.load(l)
            }
        }
    }
    /// The value for a calculation: what an object stands for.
    fn value(&mut self, f: &mut Frame, e: &Ex) -> Res<Val> {
        match self.eval(f, e)? {
            v @ Val::Obj(_) => self.plain(v),
            v => Ok(v),
        }
    }
    fn args(&mut self, f: &mut Frame, args: &[Arg]) -> Res<Args> {
        let mut o = Args::default();
        for a in args {
            let v = match &a.ex { Some(e) => self.eval(f, e)?, None => Val::Missing };
            match &a.name { Some(n) => o.named.push((n.s.clone(), v)), None => o.v.push(v) }
        }
        Ok(o)
    }
    fn load(&mut self, l: Lv) -> Res<Val> {
        match l {
            Lv::Slot(s, path) => peek(&s.borrow(), &path).cloned(),
            Lv::Field(s, _) => Ok(s.borrow().clone()),
            Lv::Val(v) => Ok(v),
            Lv::Prop(o, n, a) => excel::get(self, &o, &n, a),
        }
    }
    /// `write`: something will be put there, so a property is not read.
    fn resolve(&mut self, f: &mut Frame, e: &Ex, write: bool) -> Res<Lv> {
        const ITEM: N = N::item;
        let item = |a| (Name { n: ITEM, s: "item".into() }, a);
        Ok(match e {
            Ex::Var(v) => Lv::Slot(self.ready(f, *v)?, vec![]),
            Ex::With(i) => match &f.places[*i] { Place::With(l) => l.clone(), _ => return fail(91) },
            Ex::Index(b, args) => {
                let base = self.resolve(f, b, false)?;
                let a = self.args(f, args)?;
                let base = match base {
                    Lv::Prop(o, n, a) => Lv::Val(excel::get(self, &o, &n, a)?),
                    Lv::Field(s, _) => Lv::Val(s.borrow().clone()),
                    l => l,
                };
                match base {
                    Lv::Slot(s, mut path) => {
                        let o = match peek(&s.borrow(), &path)? { Val::Arr(_) => None, Val::Obj(o) => Some(o.clone()), _ => return fail(13) };
                        match o {
                            None => {
                                path.push(Seg::At(self.plains(a.v)?));
                                Lv::Slot(s, path)
                            }
                            Some(o) => { let (n, a) = item(a); Lv::Prop(o, n, a) }
                        }
                    }
                    Lv::Val(Val::Arr(x)) => { let k = self.plains(a.v)?; Lv::Val(x.items[x.at(&k)?].clone()) }
                    Lv::Val(Val::Obj(o)) => { let (n, a) = item(a); Lv::Prop(o, n, a) }
                    _ => return fail(13),
                }
            }
            Ex::Member(b, n, args) => {
                let base = match self.resolve(f, b, false)? {
                    Lv::Prop(o, n, a) => Lv::Val(excel::get(self, &o, &n, a)?),
                    Lv::Field(s, _) => Lv::Val(s.borrow().clone()),
                    l => l,
                };
                let o = match base {
                    Lv::Slot(s, mut path) => {
                        let o = match peek(&s.borrow(), &path)? { Val::Rec(_) => None, Val::Obj(o) => Some(o.clone()), _ => return fail(424) };
                        let Some(o) = o else {
                            path.push(Seg::Field(n.s.clone()));
                            if !args.is_empty() {
                                let a = self.args(f, args)?;
                                path.push(Seg::At(self.plains(a.v)?));
                            }
                            return Ok(Lv::Slot(s, path));
                        };
                        o
                    }
                    Lv::Val(Val::Obj(o)) => o,
                    Lv::Val(Val::Rec(r)) => return Ok(Lv::Val(peek(&Val::Rec(r), &[Seg::Field(n.s.clone())])?.clone())),
                    _ => return fail(424),
                };
                if let Obj::Inst(i) = &o {
                    let unit = &self.prog.units[i.unit];
                    if !write && let Some(l) = unit.procs.get(&*n.s) {
                        let k = l.iter().copied().find(|k| !matches!(self.prog.procs[*k].sort, Sort::Let | Sort::Set)).ok_or_else(|| fault(450))?;
                        // A Get without parameters that is asked for an element.
                        if self.prog.procs[k].params.is_empty() && !args.is_empty() {
                            let v = self.call(f, k, &[], Some(i.clone()))?;
                            let a = self.args(f, args)?;
                            return Ok(match v {
                                Val::Arr(x) => { let k = self.plains(a.v)?; Lv::Val(x.items[x.at(&k)?].clone()) }
                                Val::Obj(o) => { let (n, a) = item(a); Lv::Prop(o, n, a) }
                                _ => return fail(450),
                            });
                        }
                        return Ok(Lv::Val(self.call(f, k, args, Some(i.clone()))?));
                    }
                    if let Some(k) = unit.fields.iter().position(|d| d.name.eq_ignore_ascii_case(&n.s)) {
                        let (s, d) = (i.fields[k].clone(), unit.fields[k].clone());
                        let empty = matches!(&*s.borrow(), Val::Obj(Obj::Nothing));
                        if let Some(c) = d.new.filter(|_| empty) {
                            let o = self.create(&c)?;
                            *s.borrow_mut() = o;
                        }
                        if args.is_empty() {
                            // A record or an array is changed in its place.
                            return Ok(if matches!(&*s.borrow(), Val::Rec(_) | Val::Arr(_)) { Lv::Slot(s.clone(), vec![]) } else { Lv::Field(s.clone(), d.ty) });
                        }
                        let a = self.args(f, args)?;
                        let o = match &*s.borrow() { Val::Obj(o) => Some(o.clone()), _ => None };
                        return Ok(match o {
                            Some(o) => { let (n, a) = item(a); Lv::Prop(o, n, a) }
                            None => Lv::Slot(s, vec![Seg::At(self.plains(a.v)?)]),
                        });
                    }
                }
                Lv::Prop(o, n.clone(), self.args(f, args)?)
            }
            e => Lv::Val(self.eval(f, e)?),
        })
    }
    fn plains(&mut self, mut v: Vec<Val>) -> Res<Vec<Val>> {
        for x in &mut v {
            if matches!(x, Val::Obj(_)) {
                *x = self.plain(std::mem::replace(x, Val::Empty))?;
            }
        }
        Ok(v)
    }

    fn assign(&mut self, f: &mut Frame, to: &Ex, v: Val, set: bool) -> Res<()> {
        match to {
            Ex::Var(x) => {
                let ty = self.ty(f, *x);
                let slot = self.slot(f, *x);
                if !set && ty == Type::Obj {
                    // An object without Set: its default property takes the value.
                    let o = self.ready(f, *x)?.borrow().clone();
                    return match o { Val::Obj(Obj::Nothing) => fail(91), Val::Obj(o) => excel::put(self, &o, &Name { n: N::value, s: "value".into() }, Args::default(), v, false), _ => fail(91) };
                }
                if matches!(ty, Type::Arr(_)) && !self.decl(f, *x).dims.is_empty() {
                    return say(13, "a fixed array cannot be assigned as a whole");
                }
                let v = self.convert(v, &ty)?;
                *slot.borrow_mut() = v;
                Ok(())
            }
            Ex::Index(b, args) if !set => {
                if let (Ex::Var(Var::Local(i)), [Arg { ex: Some(a), .. }]) = (&**b, &args[..]) {
                    let k = self.value(f, a)?;
                    let v = if matches!(v, Val::Obj(_)) { self.plain(v)? } else { v };
                    if let Val::Arr(a) = &mut *f.vars[*i].borrow_mut() {
                        let at = a.at(std::slice::from_ref(&k))?;
                        let a = Rc::make_mut(a);
                        a.items[at] = v.to(&a.ty)?;
                        return Ok(());
                    }
                    return self.assign_to(f, to, v, set);
                }
                self.assign_to(f, to, v, set)
            }
            Ex::Call(i, args) => {
                let p = &self.prog.procs[*i];
                let l = &self.prog.units[p.module].procs[&p.name.to_lowercase()];
                let want = if set { Sort::Set } else { Sort::Let };
                let Some(k) = l.iter().copied().find(|k| self.prog.procs[*k].sort == want) else {
                    // f(1) = 2 where f gives an object
                    let o = self.eval(f, to)?;
                    return match o { Val::Obj(o) if !set => excel::put(self, &o, &Name { n: N::value, s: "value".into() }, Args::default(), v, false), _ => fail(450) };
                };
                let mut a = self.args(f, args)?.v;
                a.push(v);
                self.call_vals(k, a, f.me.clone()).map(drop)
            }
            _ => self.assign_to(f, to, v, set),
        }
    }
    fn assign_to(&mut self, f: &mut Frame, to: &Ex, v: Val, set: bool) -> Res<()> {
        let v = if !set && matches!(v, Val::Obj(_)) { self.plain(v)? } else { v };
        match self.resolve(f, to, true)? {
            Lv::Slot(s, path) => {
                let prog = self.prog.clone();
                let mut b = s.borrow_mut();
                store(&mut b, &path, v, &prog)
            }
            Lv::Field(s, ty) => {
                let v = self.convert(v, &ty)?;
                *s.borrow_mut() = v;
                Ok(())
            }
            Lv::Prop(o, n, a) => excel::put(self, &o, &n, a, v, set),
            Lv::Val(Val::Obj(o)) if !set => excel::put(self, &o, &Name { n: N::value, s: "value".into() }, Args::default(), v, false),
            Lv::Val(_) => say(1004, "nothing can be assigned to this"),
        }
    }

    /// Calls a procedure; ByRef arguments share their variable.
    fn call(&mut self, f: &mut Frame, i: usize, args: &[Arg], me: Option<Rc<Inst>>) -> Res<Val> {
        let mut p = self.prog.procs[i].clone();
        if matches!(p.sort, Sort::Let | Sort::Set) {
            let l = &self.prog.units[p.module].procs[&p.name.to_lowercase()];
            p = l.iter().map(|k| &self.prog.procs[*k]).find(|p| p.sort == Sort::Get).ok_or_else(|| fault(450))?.clone();
        }
        let many = p.params.last().is_some_and(|p| p.rest);
        if args.len() > p.params.len() && !many {
            // A function without parameters that gives a list: f(1)
            if p.params.is_empty() {
                let v = self.run(p, vec![], me)?;
                let a = self.args(f, args)?;
                return match v {
                    Val::Arr(x) => { let k = self.plains(a.v)?; Ok(x.items[x.at(&k)?].clone()) }
                    Val::Obj(o) => excel::get(self, &o, &Name { n: N::item, s: "item".into() }, a),
                    _ => fail(450),
                };
            }
            return fail(450);
        }
        let mut slots = Vec::with_capacity(p.locals.len());
        let mut back: Vec<(Slot, Vec<Seg>, Slot)> = vec![];
        for (k, q) in p.params.iter().enumerate() {
            if q.rest {
                let mut l = vec![];
                for a in args.iter().skip(k) {
                    l.push(match &a.ex { Some(e) => self.eval(f, e)?, None => Val::Missing });
                }
                slots.push(Rc::new(RefCell::new(Val::array(l, 0))));
                continue;
            }
            let named = args.iter().find(|a| a.name.as_ref().is_some_and(|n| n.s.eq_ignore_ascii_case(&q.decl.name)));
            let e = named.or(args.get(k).filter(|a| a.name.is_none())).and_then(|a| a.ex.as_ref());
            let Some(e) = e else {
                slots.push(Rc::new(RefCell::new(self.param(q, Val::Missing)?)));
                continue;
            };
            if q.by_ref {
                match e {
                    Ex::Var(v) => {
                        let ty = self.ty(f, *v);
                        if ty == q.decl.ty || q.decl.ty == Type::Variant || matches!((&ty, &q.decl.ty), (Type::Arr(_), Type::Arr(_)) | (Type::Variant, Type::Arr(_))) {
                            slots.push(self.ready(f, *v)?);
                            continue;
                        }
                    }
                    Ex::Index(..) | Ex::Member(..) => {
                        let l = self.resolve(f, e, false)?;
                        if let Lv::Slot(s, path) = l {
                            let v = peek(&s.borrow(), &path)?.clone();
                            let t = Rc::new(RefCell::new(self.param(q, v)?));
                            back.push((s, path, t.clone()));
                            slots.push(t);
                        } else {
                            let v = self.load(l)?;
                            slots.push(Rc::new(RefCell::new(self.param(q, v)?)));
                        }
                        continue;
                    }
                    _ => {}
                }
            }
            let v = self.eval(f, e)?;
            slots.push(Rc::new(RefCell::new(self.param(q, v)?)));
        }
        if args.iter().any(|a| a.name.as_ref().is_some_and(|n| !p.params.iter().any(|q| q.decl.name.eq_ignore_ascii_case(&n.s)))) {
            return fail(448);
        }
        let r = self.run(p, slots, me);
        let prog = self.prog.clone();
        for (s, path, t) in back {
            let v = t.borrow().clone();
            // The place may be gone by now, after a ReDim.
            let _ = store(&mut s.borrow_mut(), &path, v, &prog);
        }
        r
    }

    /// New Something, or CreateObject.
    pub fn create(&mut self, n: &str) -> Res<Val> {
        if let Some(u) = self.prog.units.iter().position(|u| u.kind == Some(Kind::Class) && u.name.eq_ignore_ascii_case(n)) {
            let prog = self.prog.clone();
            let i = Rc::new(Inst { unit: u, fields: prog.units[u].fields.iter().map(|d| Rc::new(RefCell::new(zero(d, &prog)))).collect() });
            if let Some(p) = prog.units[u].procs.get("class_initialize") {
                self.call_vals(p[0], vec![], Some(i.clone()))?;
            }
            return Ok(Val::Obj(Obj::Inst(i)));
        }
        let coll = |kind, base| Obj::Coll(Rc::new(RefCell::new(Coll { items: vec![], kind, base })));
        Ok(Val::Obj(match n.rsplit('.').next().unwrap() {
            "collection" => coll("Collection", 1),
            "arraylist" => coll("ArrayList", 0),
            "dictionary" => Obj::Dict(Default::default()),
            "regexp" => Obj::Regex(Default::default()),
            "filesystemobject" => Obj::Fso,
            _ if n == "excel.application" || n == "application" => Obj::App,
            _ => return say(429, format!("{n} is not supported: only macros' own classes, Collection, Dictionary, RegExp, ArrayList and FileSystemObject are")),
        }))
    }
    /// Tells the macros of a sheet that cells changed.
    pub fn changed(&mut self, r: &Rc<Rng>) -> Res<()> {
        if !self.ui.events || self.events > 0 || self.w.sheets[r.sheet].book != self.home {
            return Ok(());
        }
        let hit = |vm: &Vm, code: &str, p: &str| vm.prog.units.iter().find(|u| u.name.eq_ignore_ascii_case(code)).and_then(|u| u.procs.get(p)).map(|p| p[0]);
        let own = hit(self, &self.w.sheets[r.sheet].code, "worksheet_change");
        let all = hit(self, &self.w.books[self.home].code, "workbook_sheetchange");
        let target = Val::Obj(Obj::Range(r.clone()));
        // A handler that writes again calls itself in Excel, up to a point; once is enough here.
        self.events += 1;
        let mut go = || {
            if let Some(i) = own {
                self.call_vals(i, vec![target.clone()], None)?;
            }
            if let Some(i) = all {
                self.call_vals(i, vec![Val::Obj(Obj::Sheet(r.sheet)), target.clone()], None)?;
            }
            Ok(())
        };
        let x = go();
        self.events -= 1;
        x
    }
}

fn negate_zero(by: &Val) -> Val {
    // Adds nothing, but makes the counter as wide as the step.
    match by { Val::Single(_) => Val::Single(0.0), Val::Double(_) => Val::Double(0.0), Val::Long(_) => Val::Long(0), Val::Money(_) => Val::Money(0), Val::Date(_) => Val::Double(0.0), _ => Val::Int(0) }
}
fn kind(v: &Val) -> Type {
    match v {
        Val::Byte(_) => Type::Byte,
        Val::Int(_) => Type::Int,
        Val::Long(_) => Type::Long,
        Val::Big(_) => Type::Big,
        Val::Single(_) => Type::Single,
        Val::Double(_) => Type::Double,
        Val::Money(_) => Type::Money,
        Val::Date(_) => Type::Date,
        _ => Type::Variant,
    }
}
fn zero(d: &Decl, p: &Program) -> Val {
    if d.dims.is_empty() { d.ty.zero(&p.recs) } else { value::array(&d.dims, &d.ty, &p.recs, true) }
}
fn peek<'a>(v: &'a Val, path: &[Seg]) -> Res<&'a Val> {
    let mut v = v;
    for s in path {
        v = match (s, v) {
            (Seg::At(k), Val::Arr(a)) => &a.items[a.at(k)?],
            (Seg::Field(n), Val::Rec(r)) => &r.vals[r.names.iter().position(|x| x == n).ok_or_else(|| fault(438))?],
            (Seg::Field(_), _) => return fail(424),
            _ => return fail(13),
        };
    }
    Ok(v)
}
fn within(v: &mut Val, path: &[Seg], f: &mut dyn FnMut(&mut Val) -> Res<()>) -> Res<()> {
    let Some(s) = path.first() else { return f(v) };
    match (s, v) {
        (Seg::At(k), Val::Arr(a)) => {
            let i = a.at(k)?;
            within(&mut Rc::make_mut(a).items[i], &path[1..], f)
        }
        (Seg::Field(n), Val::Rec(r)) => {
            let i = r.names.iter().position(|x| x == n).ok_or_else(|| fault(438))?;
            within(&mut Rc::make_mut(r).vals[i], &path[1..], f)
        }
        _ => fail(13),
    }
}
/// Puts a value into an element or a field, in the type that it has.
fn store(v: &mut Val, path: &[Seg], x: Val, p: &Program) -> Res<()> {
    let ty = match path.split_last() {
        None => Type::Variant,
        Some((last, before)) => match (last, peek(v, before)?) {
            (Seg::At(_), Val::Arr(a)) => a.ty.clone(),
            (Seg::Field(n), Val::Rec(r)) => {
                let i = r.names.iter().position(|x| x == n).ok_or_else(|| fault(438))?;
                let (t, d) = &p.recs[r.ty].fields[i];
                if d.is_empty() { t.clone() } else { Type::Arr(Box::new(t.clone())) }
            }
            _ => return fail(13),
        },
    };
    let mut x = Some(x.to(&ty)?);
    within(v, path, &mut |v| {
        *v = x.take().unwrap();
        Ok(())
    })
}
impl From<Fault> for String {
    fn from(f: Fault) -> String {
        f.0.1
    }
}
