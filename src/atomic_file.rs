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
    os_err(&e, format!("Failed to write file: {e}"))
}

/// An `OSError` carrying `e`'s OS error code, which Python turns into the
/// matching subclass: `PermissionError`, `FileNotFoundError` and so on.
pub fn os_err(e: &std::io::Error, message: String) -> PyErr {
    match e.raw_os_error() {
        // On Windows the code is a Windows error, not an errno: passed as
        // `winerror`, Python maps it to the errno and the subclass itself.
        #[cfg(windows)]
        Some(code) => {
            PyErr::new::<pyo3::exceptions::PyOSError, _>((0, message, Option::<String>::None, code))
        }
        #[cfg(not(windows))]
        Some(code) => PyErr::new::<pyo3::exceptions::PyOSError, _>((code, message)),
        None => PyErr::new::<pyo3::exceptions::PyOSError, _>(message),
    }
}

/// What is already at the target, in one `stat`.
enum Existing {
    /// Nothing there, or nothing readable: a temporary file has nothing to
    /// preserve and nothing to follow.
    Absent,
    /// A regular file, whose mode the replacement should inherit.
    RegularFile(std::fs::Metadata),
    /// A FIFO, a device such as `/dev/stdout`, a socket, a directory, or a
    /// symlink, which a rename would replace with a regular file instead of
    /// following. Also a file the caller may not write, which a rename would
    /// replace anyway since it only checks the directory, and a hard-linked
    /// file, whose other names a rename would leave on the old content.
    /// These are written through directly.
    Special,
}

fn look_at(path: &Path) -> Existing {
    match std::fs::symlink_metadata(path) {
        Ok(meta) if meta.file_type().is_file() => {
            if hard_linked(path, &meta)
                || std::fs::OpenOptions::new().write(true).open(path).is_err()
            {
                Existing::Special
            } else {
                Existing::RegularFile(meta)
            }
        }
        Ok(_) => Existing::Special,
        Err(_) => Existing::Absent,
    }
}

#[cfg(unix)]
fn hard_linked(_: &Path, meta: &std::fs::Metadata) -> bool {
    std::os::unix::fs::MetadataExt::nlink(meta) > 1
}

/// The link count, from `GetFileInformationByHandle`: std keeps
/// `number_of_links` unstable on Windows.
#[cfg(windows)]
fn hard_linked(path: &Path, _: &std::fs::Metadata) -> bool {
    use std::os::windows::io::AsRawHandle;

    #[repr(C)]
    struct FileTime {
        low: u32,
        high: u32,
    }
    #[repr(C)]
    struct ByHandleFileInformation {
        attributes: u32,
        creation: FileTime,
        last_access: FileTime,
        last_write: FileTime,
        volume_serial: u32,
        size_high: u32,
        size_low: u32,
        links: u32,
        index_high: u32,
        index_low: u32,
    }
    #[link(name = "kernel32")]
    extern "system" {
        fn GetFileInformationByHandle(
            file: *mut std::ffi::c_void,
            info: *mut ByHandleFileInformation,
        ) -> i32;
    }
    // A file that cannot be opened to read is told apart by the open for
    // writing that follows, so `false` here only means "not known linked".
    let Ok(file) = std::fs::File::open(path) else {
        return false;
    };
    let mut info = std::mem::MaybeUninit::<ByHandleFileInformation>::uninit();
    // SAFETY: the handle is open for the call, and the struct matches the
    // Win32 BY_HANDLE_FILE_INFORMATION layout the call fills.
    let ok = unsafe { GetFileInformationByHandle(file.as_raw_handle(), info.as_mut_ptr()) };
    ok != 0 && unsafe { info.assume_init() }.links > 1
}

#[cfg(not(any(unix, windows)))]
fn hard_linked(_: &Path, _: &std::fs::Metadata) -> bool {
    false
}

/// A sibling path for the temporary file. It must share the directory, since
/// `rename` is only atomic within one filesystem. The pid and a counter keep
/// two concurrent writes to one target apart, so the name taken from the
/// target is only a readable hint: a non-UTF-8 one is taken lossily, and a
/// long one is cut so the whole name stays within NAME_MAX (255 bytes).
fn temp_path_for(path: &Path) -> Option<PathBuf> {
    use std::sync::atomic::{AtomicU64, Ordering};
    static COUNTER: AtomicU64 = AtomicU64::new(0);
    const NAME_MAX: usize = 255;

    let name = path.file_name()?.to_string_lossy();
    let dir = match path.parent() {
        Some(p) if !p.as_os_str().is_empty() => p,
        _ => Path::new("."),
    };
    let suffix = format!(
        ".{}.{}.tmp",
        std::process::id(),
        COUNTER.fetch_add(1, Ordering::Relaxed)
    );
    let mut keep = name.len().min(NAME_MAX - 1 - suffix.len());
    while !name.is_char_boundary(keep) {
        keep -= 1;
    }
    Some(dir.join(format!(".{}{suffix}", &name[..keep])))
}

/// A temporary file standing in for `target`, or `None` when one cannot: the
/// target is not a regular file, or the directory takes no new file. The
/// caller then writes the target directly.
pub fn create_beside(target: &Path) -> Option<(File, PathBuf)> {
    let existing = look_at(target);
    if matches!(existing, Existing::Special) {
        return None;
    }
    // `create_new` neither follows nor reuses what already sits at the name,
    // which is predictable: a symlink planted there would redirect the write.
    // The counter moves on with each call, so the next try gets a new name.
    let (file, temp) = (0..100).find_map(|_| {
        let temp = temp_path_for(target)?;
        match std::fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&temp)
        {
            Ok(file) => Some(Some((file, temp))),
            Err(e) if e.kind() == std::io::ErrorKind::AlreadyExists => None,
            Err(_) => Some(None),
        }
    })??;
    if let Existing::RegularFile(meta) = existing {
        // The rename brings a new inode, owned by whoever writes. A file
        // someone else owns, or that sits in another group, would change
        // hands, so it is written in place instead.
        if !same_owner(&meta, &file) {
            drop(file);
            let _ = std::fs::remove_file(&temp);
            return None;
        }
        // Keep the target's mode, which would otherwise come from the umask.
        let _ = std::fs::set_permissions(&temp, meta.permissions());
    }
    Some((file, temp))
}

#[cfg(unix)]
fn same_owner(target: &std::fs::Metadata, temp: &File) -> bool {
    use std::os::unix::fs::MetadataExt;
    temp.metadata()
        .is_ok_and(|t| t.uid() == target.uid() && t.gid() == target.gid())
}

#[cfg(not(unix))]
fn same_owner(_: &std::fs::Metadata, _: &File) -> bool {
    true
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

    /// Flush the finished file to disk, close it and rename it onto
    /// `target`. Without the sync a write error the OS reports late, or a
    /// crash soon after, could leave an empty or partial file renamed over
    /// the old one; on an error the temporary is removed instead.
    pub fn place(mut self, target: &Path) -> std::io::Result<()> {
        if let Some(file) = self.file.take() {
            file.sync_all()?;
        }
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
