//! The files of a macro. What it writes stays in memory until the macro is done; then all of it is stored, or none.

use std::collections::BTreeMap;
use std::io::{Error, ErrorKind, Result};
use std::path::{Path, PathBuf};
use std::rc::Rc;

#[derive(Clone, PartialEq)]
enum Entry {
    File(Rc<[u8]>),
    Dir,
    Gone,
}
#[derive(Default)]
pub struct Files {
    new: BTreeMap<String, (PathBuf, Entry)>,
}

/// Windows does not tell A.txt from a.txt.
fn key(p: &Path) -> String {
    let s = p.to_string_lossy();
    if cfg!(windows) { s.to_lowercase() } else { s.into_owned() }
}

impl Files {
    fn entry(&self, p: &Path) -> Option<&Entry> {
        self.new.get(&key(p)).map(|e| &e.1)
    }
    fn set(&mut self, p: &Path, e: Entry) {
        self.new.insert(key(p), (p.into(), e));
    }
    pub fn is_file(&self, p: &Path) -> bool {
        self.entry(p).map_or_else(|| p.is_file(), |e| matches!(e, Entry::File(_)))
    }
    pub fn is_dir(&self, p: &Path) -> bool {
        self.entry(p).map_or_else(|| p.is_dir(), |e| *e == Entry::Dir)
    }
    pub fn exists(&self, p: &Path) -> bool {
        self.is_file(p) || self.is_dir(p)
    }
    pub fn read(&self, p: &Path) -> Result<Vec<u8>> {
        match self.entry(p) {
            None => std::fs::read(p),
            Some(Entry::File(b)) => Ok(b.to_vec()),
            Some(Entry::Dir) => Err(ErrorKind::PermissionDenied.into()),
            Some(Entry::Gone) => Err(ErrorKind::NotFound.into()),
        }
    }
    pub fn len(&self, p: &Path) -> Result<u64> {
        match self.entry(p) {
            None => std::fs::metadata(p).map(|m| m.len()),
            Some(Entry::File(b)) => Ok(b.len() as u64),
            Some(Entry::Dir) => Ok(0),
            Some(Entry::Gone) => Err(ErrorKind::NotFound.into()),
        }
    }
    pub fn write(&mut self, p: &Path, b: &[u8]) -> Result<()> {
        if self.is_dir(p) || self.entry(p).is_none() && std::fs::metadata(p).is_ok_and(|m| m.permissions().readonly()) {
            return Err(ErrorKind::PermissionDenied.into());
        }
        if !p.parent().is_some_and(|d| self.is_dir(d)) {
            return Err(ErrorKind::NotFound.into());
        }
        self.set(p, Entry::File(b.into()));
        Ok(())
    }
    pub fn remove(&mut self, p: &Path) -> Result<()> {
        if !self.is_file(p) {
            return Err(ErrorKind::NotFound.into());
        }
        self.set(p, Entry::Gone);
        Ok(())
    }
    pub fn copy(&mut self, from: &Path, to: &Path) -> Result<()> {
        let b = self.read(from)?;
        self.write(to, &b)
    }
    pub fn make_dir(&mut self, p: &Path) -> Result<()> {
        if self.exists(p) {
            return Err(ErrorKind::AlreadyExists.into());
        }
        self.set(p, Entry::Dir);
        Ok(())
    }
    pub fn remove_dir(&mut self, p: &Path) -> Result<()> {
        if !self.is_dir(p) {
            return Err(ErrorKind::NotFound.into());
        }
        if !self.list(p).is_empty() {
            return Err(Error::other("the folder is not empty"));
        }
        self.set(p, Entry::Gone);
        Ok(())
    }
    /// A file or a folder with all that is in it.
    pub fn rename(&mut self, from: &Path, to: &Path) -> Result<()> {
        if self.is_file(from) {
            self.copy(from, to)?;
            return self.remove(from);
        }
        if to.starts_with(from) {
            return Err(Error::other("a folder cannot move into itself"));
        }
        let list = self.list(from);
        if !self.is_dir(from) {
            return Err(ErrorKind::NotFound.into());
        }
        self.make_dir(to)?;
        for p in list {
            self.rename(&p, &to.join(p.file_name().unwrap_or_default()))?;
        }
        self.remove_dir(from)
    }
    /// What lies in a folder.
    pub fn list(&self, d: &Path) -> Vec<PathBuf> {
        let on_disk = if self.entry(d).is_some() { vec![] } else { std::fs::read_dir(d).map_or(vec![], |r| r.flatten().map(|e| e.path()).collect()) };
        let new = self.new.values().filter(|e| e.0.parent() == Some(d) && e.1 != Entry::Gone).map(|e| e.0.clone());
        on_disk.into_iter().filter(|p| self.entry(p).is_none()).chain(new).collect()
    }

    /// Each file or folder that would be different: what happens to it, and its path.
    pub fn changes(&self) -> Vec<(&'static str, &Path)> {
        let what = |p: &Path, e: &Entry| match (e, p.is_file(), p.is_dir()) {
            (Entry::Gone, false, false) | (Entry::Dir, _, true) => None,
            (Entry::Gone, _, true) => Some("remove_folder"),
            (Entry::Gone, ..) => Some("delete"),
            (Entry::Dir, ..) => Some("create_folder"),
            (Entry::File(_), false, _) => Some("create"),
            (Entry::File(b), ..) => std::fs::read(p).map_or(true, |old| old != **b).then_some("replace"),
        };
        self.new.values().filter_map(|(p, e)| Some((what(p, e)?, &**p))).collect()
    }

    /// Stores everything, and `output` as a file that must not be there yet. After an error all is as it was.
    pub fn commit(&mut self, output: Option<(&Path, &[u8])>) -> std::result::Result<(), String> {
        let mut undo: Vec<Undo> = vec![];
        let done = self.store(output, &mut undo);
        if done.is_err() {
            for u in undo.into_iter().rev() {
                let _ = match u {
                    Undo::Remove(p) => std::fs::remove_file(p),
                    Undo::RemoveDir(p) => std::fs::remove_dir(p),
                    Undo::MakeDir(p) => std::fs::create_dir(p),
                    Undo::Back(from, to) => std::fs::rename(from, to),
                };
            }
            return done;
        }
        for u in undo {
            // The old files are of no more use.
            if let Undo::Back(old, _) = u {
                let _ = std::fs::remove_file(old);
            }
        }
        self.new.clear();
        Ok(())
    }

    fn store(&self, output: Option<(&Path, &[u8])>, undo: &mut Vec<Undo>) -> std::result::Result<(), String> {
        let wrong = |p: &Path, e: Error| format!("Could not store {}: {e}. No file was changed.", p.display());
        let changes = self.changes();
        // Parents come before what is in them.
        for (_, p) in changes.iter().filter(|c| c.0 == "create_folder") {
            std::fs::create_dir(p).map_err(|e| wrong(p, e))?;
            undo.push(Undo::RemoveDir(p.to_path_buf()));
        }
        // First all contents go to the disk, which is where most things go wrong.
        let mut ready = vec![];
        let mut stage = |p: &Path, b: &[u8]| -> std::result::Result<PathBuf, String> {
            let t = spare(p);
            undo.push(Undo::Remove(t.clone()));
            put(&t, b).map_err(|e| wrong(p, e))?;
            Ok(t)
        };
        for (what, p) in &changes {
            if let Some(Entry::File(b)) = self.entry(p) {
                ready.push((Some(stage(p, b)?), *what, *p));
            } else if *what == "delete" {
                ready.push((None, *what, *p));
            }
        }
        let output = output.map(|(p, b)| Ok::<_, String>((stage(p, b)?, p))).transpose()?;
        for (t, what, p) in ready {
            if what != "create" {
                let old = spare(p);
                std::fs::rename(p, &old).map_err(|e| wrong(p, e))?;
                undo.push(Undo::Back(old, p.into()));
            }
            if let Some(t) = t {
                claim(&t, p).map_err(|e| wrong(p, e))?;
                undo.push(Undo::Remove(p.into()));
            }
        }
        for (_, p) in changes.iter().rev().filter(|c| c.0 == "remove_folder") {
            std::fs::remove_dir(p).map_err(|e| wrong(p, e))?;
            undo.push(Undo::MakeDir(p.to_path_buf()));
        }
        if let Some((t, p)) = output {
            claim(&t, p).map_err(|e| {
                if e.kind() == ErrorKind::AlreadyExists { format!("{} already exists. Choose a new filename.", p.display()) } else { wrong(p, e) }
            })?;
        }
        Ok(())
    }
}

enum Undo {
    Remove(PathBuf),
    RemoveDir(PathBuf),
    MakeDir(PathBuf),
    Back(PathBuf, PathBuf),
}

/// A name next to a file that nothing has yet.
fn spare(p: &Path) -> PathBuf {
    let name = p.file_name().unwrap_or_default().to_string_lossy();
    (0u32..).map(|n| p.with_file_name(format!(".{name}.{}-{n}.tmp", std::process::id()))).find(|p| !p.exists()).unwrap_or_default()
}
fn put(p: &Path, b: &[u8]) -> Result<()> {
    use std::io::Write;
    let mut f = std::fs::OpenOptions::new().write(true).create_new(true).open(p)?;
    f.write_all(b)?;
    f.sync_all()
}
/// Gives a finished file its name, but never that of another file.
fn claim(from: &Path, to: &Path) -> Result<()> {
    match std::fs::hard_link(from, to) {
        Ok(()) => std::fs::remove_file(from),
        Err(e) if e.kind() == ErrorKind::AlreadyExists || to.exists() => Err(ErrorKind::AlreadyExists.into()),
        // Some drives know no second name for a file.
        Err(_) => std::fs::rename(from, to),
    }
}
