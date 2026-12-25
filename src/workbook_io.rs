//! Creating and saving a workbook: defaults, compression level, and the file or buffer it goes to.

use pyo3::prelude::*;
use pyo3::Py;
use rust_xlsxwriter::Workbook;
use std::path::PathBuf;

/// A workbook carrying this library's defaults.
///
/// ZIP64 is on. A plain zip entry stops at 4GB uncompressed — roughly 150
/// million cells — and past that the write fails after several minutes with
/// `Large file option has not been set`, followed by a second error about
/// seeking, because the packager streams the zip and cannot rewind to abort
/// the oversized entry.
///
/// It cannot be decided when the limit is reached: in constant-memory mode
/// the final size is unknown until the sheet has been written, and by then
/// the zip is half out of the door. Nor is it worth a parameter, since the
/// caller who needs it only finds out by failing. Measured cost is a flat 432
/// bytes per file whatever its size, and the output reads identically in
/// Excel, `zipfile`, openpyxl and pandas.
pub fn new_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    workbook.use_zip_large_file(true);
    workbook
}

/// Set the zip compression level, refusing a value out of range.
///
/// `set_zip_compression_level` prints to stderr and carries on with the
/// default when the level is outside 1..=9, which is the silent acceptance
/// every other option here was taught not to do.
///
/// Worth exposing at all because `save()` deflates each worksheet's XML and
/// that dominates a multi-sheet write. Measured on four sheets of 200k rows:
/// the default (6) took 1.33s of a 2.28s write, level 3 took 0.62s for a file
/// 9% larger, and level 1 took 0.30s for one 70% larger. Level 9 is strictly
/// worse than the default — 3.8x the time for 0.5% less file — so it is
/// allowed but never a good idea.
pub fn apply_compression_level(
    workbook: &mut Workbook,
    level: Option<&Bound<'_, PyAny>>,
) -> PyResult<()> {
    let Some(given) = level.filter(|v| !v.is_none()) else {
        return Ok(());
    };
    if crate::options::is_bool(given) {
        return Err(crate::options::value_err(format!(
            "compression_level must be an int from 1 to 9, not the bool {given}"
        )));
    }
    // Wider than i64 is out of range too, not an OverflowError.
    let level = match given.extract::<i64>() {
        Ok(l) => Some(l),
        Err(e) if e.is_instance_of::<pyo3::exceptions::PyOverflowError>(given.py()) => None,
        Err(e) => return Err(e),
    };
    if !level.is_some_and(|l| (1..=9).contains(&l)) {
        return Err(crate::options::value_err(format!(
            "compression_level must be between 1 and 9, not {given}. 1 is the fastest and \
             gives the largest file, 6 is the default, and 9 costs several times the time \
             for a file no smaller."
        )));
    }
    workbook.set_zip_compression_level(level.unwrap_or(6) as u8);
    Ok(())
}

/// Save a workbook to a file path or writable buffer.
pub fn save_workbook(
    py: Python,
    workbook: &mut Workbook,
    file_or_buffer: Py<PyAny>,
) -> PyResult<()> {
    // The save is where the XML is assembled and the zip is deflated — about
    // two thirds of a write, and none of it touches a Python object. Holding
    // the GIL through it means concurrent writers cannot overlap at all,
    // which is why more threads never made a standard build any faster.
    // Resolving the target is the only part that needs the GIL, so it happens
    // first and the rest runs detached.
    if let Ok(path) = file_or_buffer.extract::<PathBuf>(py) {
        return py.detach(|| {
            // The zip goes to a sibling temporary that is renamed into place,
            // so an I/O error part-way, such as a full disk, leaves the old
            // file intact rather than truncated. The crate's own `save`
            // already checks the workbook before creating the file; this
            // covers the write itself. A symlink, a FIFO, a read-only or
            // hard-linked file, or a directory with no room for a temporary
            // is written in place, as before.
            // The exception class comes from the error variant, not from the
            // fact that this is the save step.
            match crate::atomic_file::TempFile::beside(&path) {
                Some(mut temp) => {
                    workbook
                        .save_to_writer(temp.writer())
                        .map_err(crate::errors::xlsx_err)?;
                    temp.place(&path)
                        .map_err(|e| crate::atomic_file::path_err(e, &path))
                }
                None => workbook.save(&path).map_err(|e| match e {
                    rust_xlsxwriter::XlsxError::IoError(io) => {
                        crate::atomic_file::path_err(io, &path)
                    }
                    e => crate::errors::xlsx_err(e),
                }),
            }
        });
    }

    let buffer = py.detach(|| workbook.save_to_buffer().map_err(crate::errors::xlsx_err))?;
    write_bytes_to_target(py, &buffer, file_or_buffer)
}

/// Write raw bytes to a writable buffer. A path never gets here:
/// [`save_workbook`] writes those itself.
pub fn write_bytes_to_target(py: Python, bytes: &[u8], file_or_buffer: Py<PyAny>) -> PyResult<()> {
    let target = file_or_buffer.bind(py);
    let Ok(write) = target.getattr("write") else {
        return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "Argument must be a path (str or os.PathLike) or a file-like object with a 'write' method",
        ));
    };
    write_all(&write, is_raw(target)?, bytes)
}

/// Whether `target` is a raw file object, whose `write` may take part of what
/// it is given and returns None when it would block.
pub fn is_raw(target: &Bound<'_, PyAny>) -> PyResult<bool> {
    let raw_io = target.py().import("io")?.getattr("RawIOBase")?;
    target.is_instance(&raw_io)
}

/// Hand all of `bytes` to a file object's `write`.
///
/// Only a raw file object (`raw`, an `io.RawIOBase`) may take fewer bytes
/// than it is given; its count is followed up, and None means the write
/// would block. Any other writer is held to `BufferedIOBase`'s contract and
/// called once: custom writers return all sorts of values (0, None, a char
/// count), and writing the bytes again on such a value would duplicate them.
pub fn write_all(write: &Bound<'_, PyAny>, raw: bool, bytes: &[u8]) -> PyResult<()> {
    // A raw writer that keeps taking nothing would loop forever.
    const ZERO_LIMIT: u32 = 3;
    let py = write.py();
    let os_err = |msg: String| PyErr::new::<pyo3::exceptions::PyOSError, _>(msg);
    // One copy of the bytes; a short write is followed up with a slice of a
    // view on it rather than a fresh copy of the rest.
    let whole = pyo3::types::PyBytes::new(py, bytes);
    let view = if raw {
        Some(
            py.import("builtins")?
                .getattr("memoryview")?
                .call1((&whole,))?,
        )
    } else {
        None
    };
    let mut done = 0usize;
    let mut zeros = 0;
    while done < bytes.len() {
        let chunk = match &view {
            Some(view) if done > 0 => view.get_item(pyo3::types::PySlice::new(
                py,
                done as isize,
                bytes.len() as isize,
                1,
            ))?,
            _ => whole.clone().into_any(),
        };
        let n = write.call1((chunk,)).map_err(|e| {
            if !e.is_instance_of::<pyo3::exceptions::PyTypeError>(py) {
                return e;
            }
            let err = PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                "file_name: the target's write() does not take bytes. Open the file in \
                 binary mode ('wb'), or pass an io.BytesIO instead of an io.StringIO.",
            );
            err.set_cause(py, Some(e));
            err
        })?;
        if !raw {
            return Ok(());
        }
        if n.is_none() {
            let err = PyErr::new::<pyo3::exceptions::PyBlockingIOError, _>(
                "file_name: the target's write() could not take the bytes without blocking",
            );
            err.value(py).setattr("characters_written", done)?;
            return Err(err);
        }
        let not_count = || {
            os_err(format!(
                "file_name: the target's write() returned {n}, which is not a byte count"
            ))
        };
        if crate::options::is_bool(&n) {
            return Err(not_count());
        }
        let n: usize = n.extract().map_err(|_| not_count())?;
        let left = bytes.len() - done;
        if n > left {
            return Err(os_err(format!(
                "file_name: the target's write() returned {n}, more than the {left} bytes it \
                 was given"
            )));
        }
        if n == 0 {
            zeros += 1;
            if zeros == ZERO_LIMIT {
                return Err(os_err(format!(
                    "file_name: the target's write() took none of the bytes {ZERO_LIMIT} times \
                     in a row"
                )));
            }
            continue;
        }
        zeros = 0;
        done += n;
    }
    Ok(())
}
