//! Replacing a file by writing a sibling temporary and renaming it onto the
//! target, shared by the CSV and xlsx writers.
//!
//! The rename is the moment the new file appears, so a failure part-way leaves
//! whatever was already at the target untouched, and a reader sees either the
//! old file or the whole new one.

use pyo3::prelude::*;
use std::fs::File;
use std::path::{Path, PathBuf};

pub fn io_err(e: std::io::Error) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyIOError, _>(format!("Failed to write file: {e}"))
}

/// What is already at the target, in one `stat`.
enum Existing {
    /// Nothing there, or nothing readable: a temporary file has nothing to
    /// preserve and nothing to follow.
    Absent,
    /// A regular file, whose mode the replacement should inherit.
    RegularFile(std::fs::Permissions),
    /// A FIFO, a device such as `/dev/stdout`, a socket, a directory, or a
    /// symlink, which a rename would replace with a regular file instead of
    /// following. These are written through directly.
    Special,
}

fn look_at(path: &Path) -> Existing {
    match std::fs::symlink_metadata(path) {
        Ok(meta) if meta.file_type().is_file() => Existing::RegularFile(meta.permissions()),
        Ok(_) => Existing::Special,
        Err(_) => Existing::Absent,
    }
}

/// A sibling path for the temporary file. It must share the directory, since
/// `rename` is only atomic within one filesystem. The pid and a counter keep
/// two concurrent writes to one target apart.
fn temp_path_for(path: &Path) -> Option<PathBuf> {
    use std::sync::atomic::{AtomicU64, Ordering};
    static COUNTER: AtomicU64 = AtomicU64::new(0);

    let name = path.file_name()?.to_str()?;
    let dir = match path.parent() {
        Some(p) if !p.as_os_str().is_empty() => p,
        _ => Path::new("."),
    };
    Some(dir.join(format!(
        ".{name}.{}.{}.tmp",
        std::process::id(),
        COUNTER.fetch_add(1, Ordering::Relaxed)
    )))
}

/// A temporary file standing in for `target`, or `None` when one cannot: the
/// target is not a regular file, or the directory takes no new file. The
/// caller then writes the target directly.
pub fn create_beside(target: &Path) -> Option<(File, PathBuf)> {
    let existing = look_at(target);
    if matches!(existing, Existing::Special) {
        return None;
    }
    let temp = temp_path_for(target)?;
    let file = File::create(&temp).ok()?;
    // Keep the target's mode: the rename brings a new inode, which would
    // otherwise arrive with the default umask.
    if let Existing::RegularFile(mode) = existing {
        let _ = std::fs::set_permissions(&temp, mode);
    }
    Some((file, temp))
}

/// A temporary file that removes itself unless it is renamed into place, so
/// an error, or a panic, part-way leaves no stray file behind. The handle is
/// closed before the rename or the removal, which Windows can refuse on an
/// open file.
pub struct TempFile {
    file: Option<File>,
    path: PathBuf,
    placed: bool,
}

impl TempFile {
    pub fn beside(target: &Path) -> Option<Self> {
        let (file, path) = create_beside(target)?;
        Some(TempFile {
            file: Some(file),
            path,
            placed: false,
        })
    }

    pub fn writer(&mut self) -> &mut File {
        self.file
            .as_mut()
            .expect("the file is only closed when placed or dropped")
    }

    /// Close the finished file and rename it onto `target`.
    pub fn place(mut self, target: &Path) -> std::io::Result<()> {
        drop(self.file.take());
        std::fs::rename(&self.path, target)?;
        self.placed = true;
        Ok(())
    }
}

impl Drop for TempFile {
    fn drop(&mut self) {
        drop(self.file.take());
        if !self.placed {
            let _ = std::fs::remove_file(&self.path);
        }
    }
}
