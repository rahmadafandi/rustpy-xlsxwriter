//! Fast CSV writer — writes Records, Pandas, or Polars data to CSV.

use std::io::{Seek, SeekFrom, Write};

use pyo3::exceptions::PyOverflowError;
use pyo3::prelude::*;
use pyo3::types::{
    PyDate, PyDateAccess, PyDateTime, PyDelta, PyDeltaAccess, PyInt, PyTime, PyTimeAccess,
    PyTzInfo, PyTzInfoAccess,
};
use pyo3::Py;

use crate::atomic_file::io_err;
use crate::columns::{apply_selection, select_indices};
use crate::csv_text::{end_csv_row, write_csv_escaped_guarded};
use crate::datetime::located;
use crate::errors::Loc;
use crate::excel_write::NumReps;
use crate::options::value_err;
use crate::value_cascade::ColType;
use crate::value_cascade::{classify_and_write, try_cached, CellWriter};

/// Output grows to about this much before a path target is written to.
const CHUNK: usize = 64 * 1024;

/// Where `write_csv` sends its bytes.
///
/// The rows are encoded into one `Vec<u8>`, which is emptied into the target
/// whenever it passes [`CHUNK`], so memory stays at about one chunk however
/// large the file gets. The buffer already batches the writes, so a
/// `BufWriter` around the file would only copy them twice.
enum CsvSink {
    Path {
        path: std::path::PathBuf,
        /// Opened at the first chunk, not up front. A write that fails before
        /// then leaves a file already at the path untouched.
        open: Option<OpenFile>,
    },
    Writer {
        write: Py<PyAny>,
        /// A raw file object (unbuffered, a non-blocking pipe) may take fewer
        /// bytes than given; it returns the count, or None when it would
        /// block. Any other writer takes everything or raises.
        raw: bool,
        /// Bytes have been handed to `write`, which cannot take them back.
        flushed: bool,
    },
}

/// The file bytes are going into, and where it has to end up.
struct OpenFile {
    file: std::fs::File,
    /// A sibling temporary file to rename onto the target when the write
    /// finishes, or `None` when writing straight to the target.
    temp: Option<std::path::PathBuf>,
    /// Written in place to a path where nothing was before, so a failure
    /// may remove it again.
    created: bool,
}

impl CsvSink {
    fn new(py: Python, target: Py<PyAny>) -> PyResult<Self> {
        if let Ok(path) = target.extract::<std::path::PathBuf>(py) {
            return Ok(CsvSink::Path { path, open: None });
        }
        if let Ok(write) = target.getattr(py, "write") {
            let raw_io = py.import("io")?.getattr("RawIOBase")?;
            let raw = target.bind(py).is_instance(&raw_io)?;
            return Ok(CsvSink::Writer {
                write,
                raw,
                flushed: false,
            });
        }
        Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(
            "Argument must be a path (str or os.PathLike) or a file-like object with a 'write' method",
        ))
    }

    /// Open the destination at the first chunk.
    ///
    /// The bytes go to a sibling temporary file that is renamed into place at
    /// the end, so a failure part-way leaves whatever was already at the
    /// target alone and no reader ever sees half a file. Falls back to
    /// writing in place when a temporary cannot stand in for the target.
    fn open_target(path: &std::path::Path) -> PyResult<OpenFile> {
        if let Some((file, temp)) = crate::atomic_file::create_beside(path) {
            return Ok(OpenFile {
                file,
                temp: Some(temp),
                created: false,
            });
        }
        // Followed through a symlink: a dangling one gets its destination
        // created by this write.
        let created = std::fs::metadata(path).is_err();
        Ok(OpenFile {
            file: std::fs::File::create(path).map_err(io_err)?,
            temp: None,
            created,
        })
    }

    fn write_out(&mut self, output: &[u8]) -> PyResult<()> {
        match self {
            CsvSink::Path { path, open } => {
                // Without the GIL: a FIFO blocks until it is read, and its
                // reader may be a thread of this process.
                Python::attach(|py| {
                    py.detach(|| {
                        let f = match open {
                            Some(f) => f,
                            None => open.insert(Self::open_target(path)?),
                        };
                        f.file.write_all(output).map_err(io_err)
                    })
                })
            }
            CsvSink::Writer {
                write,
                raw,
                flushed,
            } => {
                if output.is_empty() {
                    return Ok(());
                }
                Python::attach(|py| write_to_python(py, write, *raw, output))?;
                *flushed = true;
                Ok(())
            }
        }
    }

    /// Write `output` out once it passes a chunk. Callers call this only
    /// between rows, so a row is never split and the per-row rewind still has
    /// the whole row to rewind.
    #[inline]
    fn row_done(&mut self, output: &mut Vec<u8>) -> PyResult<()> {
        if output.len() >= CHUNK {
            self.write_out(output)?;
            output.clear();
        }
        Ok(())
    }

    /// Whether [`Self::restart`] can take back what was written. Bytes
    /// already sent in place to a FIFO or a device have been read by the
    /// other end and cannot be, nor can bytes handed to a file object.
    fn can_restart(&self) -> bool {
        match self {
            CsvSink::Path {
                open: Some(open), ..
            } => open.temp.is_some() || open.file.metadata().is_ok_and(|m| m.is_file()),
            CsvSink::Path { open: None, .. } => true,
            CsvSink::Writer { flushed, .. } => !flushed,
        }
    }

    /// Discard everything written so far, for the Arrow path's retry.
    fn restart(&mut self, output: &mut Vec<u8>) -> PyResult<()> {
        output.clear();
        if let CsvSink::Path {
            open: Some(open), ..
        } = self
        {
            open.file.set_len(0).map_err(io_err)?;
            open.file.seek(SeekFrom::Start(0)).map_err(io_err)?;
        }
        Ok(())
    }

    /// Write the tail, then put the file in place.
    ///
    /// The rename is the moment the new file becomes visible, so a reader
    /// sees either the old file or the whole new one.
    fn finish(&mut self, output: &[u8]) -> PyResult<()> {
        self.write_out(output)?;
        if let CsvSink::Path {
            path,
            open: Some(open),
        } = self
        {
            if let Some(temp) = open.temp.take() {
                open.file.flush().map_err(io_err)?;
                std::fs::rename(&temp, &*path).map_err(|e| {
                    let _ = std::fs::remove_file(&temp);
                    io_err(e)
                })?;
            }
        }
        Ok(())
    }

    /// After an error, leave nothing half-written behind.
    ///
    /// With a temporary file the target is never touched, so only the
    /// temporary goes. Written in place, the target is a symlink, a hard link,
    /// someone else's file or a FIFO, so unlinking the name would destroy more
    /// than this write made. A regular file is emptied through the handle
    /// instead, because a truncated CSV reads as a complete one with fewer
    /// rows; a FIFO or device is left alone.
    fn abandon(self) {
        if let CsvSink::Path {
            path,
            open: Some(open),
        } = self
        {
            match open.temp {
                Some(temp) => {
                    drop(open.file);
                    let _ = std::fs::remove_file(temp);
                }
                // A file this write created is its own to remove: an empty
                // one left behind would read as a valid, empty export.
                None if open.created => {
                    drop(open.file);
                    // Unresolvable now means the destination was moved or
                    // removed meanwhile; removing `path` itself would take a
                    // symlink the user made.
                    if let Ok(real) = std::fs::canonicalize(&path) {
                        let _ = std::fs::remove_file(real);
                    }
                }
                None => {
                    if open.file.metadata().is_ok_and(|m| m.is_file()) {
                        let _ = open.file.set_len(0);
                    }
                }
            }
        }
    }
}

/// Hand `bytes` to a file object's `write`, all of them.
fn write_to_python(py: Python, write: &Py<PyAny>, raw: bool, bytes: &[u8]) -> PyResult<()> {
    let mut rest = bytes;
    loop {
        let n = write
            .call1(py, (pyo3::types::PyBytes::new(py, rest),))
            .map_err(|e| {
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
        let Ok(n) = n.extract::<usize>(py) else {
            return Err(PyErr::new::<pyo3::exceptions::PyBlockingIOError, _>(
                "the target's write() could not take the CSV without blocking",
            ));
        };
        if n == 0 {
            return Err(PyErr::new::<pyo3::exceptions::PyOSError, _>(
                "the target's write() took none of the CSV",
            ));
        }
        rest = &rest[n.min(rest.len())..];
        if rest.is_empty() {
            return Ok(());
        }
    }
}

/// Write one value through the type cache, falling back to the full cascade.
/// Returns the detected type when the cascade ran, for the caller to cache.
#[inline]
fn write_cell(
    value: &Bound<'_, PyAny>,
    cached: ColType,
    sink: &mut CsvCell<'_>,
) -> PyResult<Option<ColType>> {
    if try_cached(value, cached, sink)? {
        return Ok(None);
    }
    classify_and_write(value, sink).map(Some)
}

/// Turn a failed `try_iter` into a clear message. Skipping the loop instead
/// would write an empty file and report success.
fn not_iterable(_: PyErr) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyTypeError, _>(
        "records must be an iterable of dicts, a DataFrame, or an Arrow stream",
    )
}

/// Refuse a dict, str or bytes given as the data. Each is iterable, so the
/// records path would read its keys or characters as rows and fail on the
/// first with a message about the items.
fn refuse_one_row(data: &Bound<'_, PyAny>) -> PyResult<()> {
    use pyo3::types::{PyBytes, PyDict, PyString};
    let what = if data.cast::<PyDict>().is_ok() {
        "a dict is not a list of rows: wrap one row as [row], or pass pandas.DataFrame(...)"
    } else if data.cast::<PyString>().is_ok() || data.cast::<PyBytes>().is_ok() {
        "a str or bytes is not a list of rows: pass a list of dicts, a DataFrame or an \
         Arrow table"
    } else {
        return Ok(());
    };
    Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
        "records: {what}"
    )))
}

/// Refuse to write rows of no fields: every line would be blank.
fn refuse_no_columns(headers: &[String], selection: Option<&Vec<String>>) -> PyResult<()> {
    if !headers.is_empty() {
        return Ok(());
    }
    Err(value_err(
        if selection.is_some() {
            "columns: the list is empty, so there is nothing to write"
        } else {
            "the data has no columns, so there is nothing to write"
        }
        .to_string(),
    ))
}

/// Name the key a record carries that the header has no column for.
///
/// Only called once a record is known to have an unmatched key.
fn unknown_column(row: &Bound<'_, pyo3::types::PyDict>, headers: &[String], index: usize) -> PyErr {
    for key in row.keys().iter() {
        let Ok(name) = key.extract::<String>() else {
            return PyErr::new::<pyo3::exceptions::PyTypeError, _>("Record keys must be strings");
        };
        if !headers.contains(&name) {
            return value_err(format!(
                "record {index}: no column '{name}'. The header comes from the first record \
                 ({}), and writing this one would put more fields on the line than the header \
                 has — give every record the same keys, or name the columns you want.",
                headers.join(", ")
            ));
        }
    }
    value_err(format!("record {index}: keys do not match the header"))
}

// Not a `///` doc comment: pyo3 turns those into `__doc__`, which then
// shadows the richer stub entry in `rustpy_xlsxwriter.pyi` — the one
// mypy, IDEs and the docs site all read. Keep the prose in one place.
// Write data to CSV (file path or buffer).
//
// When `sanitize_formulas` is `true`, string fields that begin with
// `= + - @`, a tab or a carriage return are prefixed with a single quote so
// spreadsheet apps treat them as text rather than executable formulas
// (CSV-injection mitigation). It is off by default to keep output
// byte-identical for existing callers.
//
// `bom` prefixes the UTF-8 byte order mark, which is what makes Excel on
// Windows read the file as UTF-8 instead of the system code page.
//
// `columns` selects and orders the output columns; `header` writes the header
// row. Both apply to every input path.
#[pyfunction]
#[pyo3(signature = (
    records,
    file_name,
    delimiter = None,
    sanitize_formulas = false,
    bom = false,
    columns = None,
    header = true,
    na_rep = None,
    inf_value = None,
))]
#[allow(clippy::too_many_arguments)]
pub fn write_csv(
    py: Python,
    records: Py<PyAny>,
    file_name: Py<PyAny>,
    delimiter: Option<String>,
    sanitize_formulas: bool,
    bom: bool,
    columns: Option<Vec<String>>,
    header: bool,
    na_rep: Option<String>,
    inf_value: Option<String>,
) -> PyResult<()> {
    let delim = delimiter.unwrap_or_else(|| ",".to_string());
    let delim_bytes = delim.as_bytes();
    if delim_bytes.len() != 1 {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "CSV delimiter must be a single ASCII byte",
        ));
    }
    let delim_byte = delim_bytes[0];
    // A quote or line break as the separator, or a character that turns up
    // inside written numbers, dates and times (which are never quoted), makes
    // a file no reader can split back into fields.
    if matches!(delim_byte, b'"' | b'\r' | b'\n' | b'.' | b'-' | b'+' | b':')
        || delim_byte.is_ascii_alphanumeric()
    {
        return Err(value_err(format!(
            "CSV delimiter cannot be {delim:?}: a quote, a line break, a letter, a digit, or \
             '.', '-', '+' or ':' (which numbers, dates and times hold) makes the fields \
             impossible to tell apart"
        )));
    }

    // Refuse a repeated column name with the same sentence the Excel writer
    // uses. Checked here because the Arrow attempt below reaches pyarrow
    // first, which raises its own differently worded error for the same
    // mistake. Non-string column labels (pandas allows them) are left to the
    // paths that know what to do with them.
    let bound = records.bind(py);
    crate::dataframe::refuse_unsupported_data(bound)?;
    if let Ok(labels) = bound.getattr("columns") {
        if let Ok(names) = labels.extract::<Vec<String>>() {
            crate::columns::reject_duplicate_headers(&names)?;
        }
    }

    let mut target = CsvSink::new(py, file_name)?;
    let mut output: Vec<u8> = Vec::with_capacity(CHUNK + 4096);
    let reps = NumReps {
        na: na_rep.as_deref(),
        inf: inf_value.as_deref(),
    };
    let written = write_csv_rows(
        py,
        &records,
        &mut target,
        &mut output,
        delim_byte,
        sanitize_formulas,
        bom,
        columns.as_ref(),
        header,
        reps,
    )
    .and_then(|()| target.finish(&output));
    if written.is_err() {
        target.abandon();
    }
    written
}

/// The body of [`write_csv`]: everything between choosing the target and
/// finishing it. `output` holds the rows not yet passed to `target`.
#[allow(clippy::too_many_arguments)]
fn write_csv_rows(
    py: Python,
    records: &Py<PyAny>,
    target: &mut CsvSink,
    output: &mut Vec<u8>,
    delim_byte: u8,
    sanitize_formulas: bool,
    bom: bool,
    selection: Option<&Vec<String>>,
    header: bool,
    reps: NumReps<'_>,
) -> PyResult<()> {
    const BOM: &[u8] = &[0xEF, 0xBB, 0xBF];
    let bound = records.bind(py);
    if bom {
        output.extend_from_slice(BOM);
    }

    // Fast path: Arrow zero-copy if the object exposes `__arrow_c_stream__`
    // (Pandas ≥2.0, Polars). Falls back to the per-object paths below on
    // failure (e.g. empty Null-typed columns).
    if bound.hasattr("__arrow_c_stream__")? {
        // Only a DataFrame can be read again column by column. Any other
        // stream may be used up by now, and the records path would find it
        // empty and write an empty file.
        let dataframe = bound.hasattr("columns")? && bound.hasattr("dtypes")?;
        match write_csv_via_arrow(
            records,
            py,
            dataframe,
            target,
            output,
            delim_byte,
            sanitize_formulas,
            selection,
            header,
            reps,
        ) {
            Ok(()) => return Ok(()),
            // A bad `columns` is the caller's mistake, not a quirk of this
            // path, so it must not fall through to a slower one that would
            // raise the same error later.
            Err(e) if e.is_instance_of::<pyo3::exceptions::PyValueError>(py) => return Err(e),
            // The target failed to take the bytes; a retry would only write
            // them again, or hide the error behind one from the restart.
            Err(e) if e.is_instance_of::<pyo3::exceptions::PyOSError>(py) => return Err(e),
            // Ctrl-C and running out of memory are not quirks of this path
            // either.
            Err(e)
                if !e.is_instance_of::<pyo3::exceptions::PyException>(py)
                    || e.is_instance_of::<pyo3::exceptions::PyMemoryError>(py) =>
            {
                return Err(e)
            }
            Err(e) if !target.can_restart() || !dataframe => return Err(e),
            Err(_) => {}
        }
        // Part of the file may already be on disk, so the restart has to
        // reach the file as well as the buffer.
        target.restart(output)?;
        if bom {
            output.extend_from_slice(BOM);
        }
    }

    if bound.hasattr("columns")? {
        // `str()` of each label, as Arrow names its fields: pandas allows
        // labels such as `0`.
        let all_columns: Vec<String> = bound
            .getattr("columns")?
            .try_iter()?
            .map(|label| label?.str().map(|s| s.to_string()))
            .collect::<PyResult<_>>()?;
        let indices = select_indices(&all_columns, selection, &[])?;
        let columns = apply_selection(all_columns, indices.as_ref());
        refuse_no_columns(&columns, selection)?;
        if header {
            write_csv_row_strings(output, &columns, delim_byte, sanitize_formulas);
        }

        // The fallback refuses what the Arrow path refuses.
        let positions: Vec<usize> = match &indices {
            Some(ix) => ix.clone(),
            None => (0..columns.len()).collect(),
        };
        let dtypes: Vec<Bound<'_, PyAny>> = bound
            .getattr("dtypes")?
            .try_iter()?
            .collect::<PyResult<_>>()?;
        for (name, &i) in columns.iter().zip(&positions) {
            crate::dataframe::check_dtype(name, &dtypes[i])?;
        }
        let single: Vec<bool> = positions
            .iter()
            .map(|&i| is_single_float(&dtypes[i]))
            .collect();
        // Each column is read as Python lists one block of rows at a time,
        // so each keeps its own type (a row of pandas `.values` would upcast
        // an all-numeric frame to float64) and memory stays at one block.
        let polars = crate::dataframe::is_polars_frame(bound)?;
        if polars {
            crate::dataframe::refuse_polars_far_years(bound, &positions)?;
        }
        let series: Vec<Bound<'_, PyAny>> = positions
            .iter()
            .map(|&i| {
                if polars {
                    bound.call_method1("to_series", (i,))
                } else {
                    // Pandas, by position: labels need not be strings.
                    bound
                        .getattr("iloc")?
                        .get_item((pyo3::types::PySlice::full(py), i))
                }
            })
            .collect::<PyResult<_>>()?;
        const BLOCK: usize = 65536;
        let nrows: usize = bound.len()?;
        for start in (0..nrows).step_by(BLOCK) {
            let len = BLOCK.min(nrows - start);
            let blocks: Vec<Bound<pyo3::types::PyList>> = series
                .iter()
                .zip(&columns)
                .map(|(s, name)| {
                    let block = if polars {
                        s.call_method1("slice", (start, len))?
                            .call_method0("to_list")
                            .map_err(|e| crate::errors::polars_read_err(e, name))?
                    } else {
                        let rows = pyo3::types::PySlice::new(
                            py,
                            start as isize,
                            (start + len) as isize,
                            1,
                        );
                        s.getattr("iloc")?.get_item(rows)?.call_method0("tolist")?
                    };
                    block.cast_into().map_err(Into::into)
                })
                .collect::<PyResult<_>>()?;
            for row in 0..len {
                let row_start = output.len();
                for (i, block) in blocks.iter().enumerate() {
                    if i > 0 {
                        output.push(delim_byte);
                    }
                    let item = block.get_item(row)?;
                    let loc = Loc::Column(&columns[i]);
                    crate::value_cascade::refuse_nested(&item, loc)?;
                    let mut sink = CsvCell::new(output, delim_byte, sanitize_formulas, reps, loc);
                    sink.utc = true;
                    sink.single = single[i];
                    classify_and_write(&item, &mut sink).map_err(|e| located(e, &item, || loc))?;
                }
                end_csv_row(output, row_start, columns.len());
                target.row_done(output)?;
            }
        }
    } else {
        // Records path (list of dicts / generator). First-row type cache
        // mirrors the Excel Records path — skips the full type cascade
        // after the first row when the column's Python type is stable.
        let mut headers: Vec<String> = Vec::new();
        let mut headers_written = false;
        let mut col_types: Vec<ColType> = Vec::new();
        // The first record's key objects, for the pointer check below.
        let mut header_keys: Vec<Py<pyo3::types::PyString>> = Vec::new();

        refuse_one_row(bound)?;
        let rows: pyo3::Bound<'_, pyo3::types::PyIterator> =
            bound.try_iter().map_err(not_iterable)?;
        for (index, row_res) in rows.enumerate() {
            let row_obj = row_res?;
            let row_dict = row_obj.cast::<pyo3::types::PyDict>().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "Items in records must be dictionaries",
                )
            })?;

            if !headers_written {
                let mut keys: Vec<String> = Vec::new();
                for key in row_dict.keys().iter() {
                    let key = key.cast_into::<pyo3::types::PyString>().map_err(|_| {
                        PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                            "Record keys must be strings",
                        )
                    })?;
                    keys.push(key.to_str()?.to_owned());
                    header_keys.push(key.unbind());
                }
                // Validated against the first row, which is the only row whose
                // keys are known before the stream is consumed.
                headers = apply_selection(
                    keys.clone(),
                    select_indices(&keys, selection, &[])?.as_ref(),
                );
                refuse_no_columns(&headers, selection)?;
                if header {
                    write_csv_row_strings(output, &headers, delim_byte, sanitize_formulas);
                }
                col_types.resize(headers.len(), ColType::Unknown);
                headers_written = true;
            }

            // Fast path: a record reusing the first one's key objects in the
            // same order is written from its own iteration order. One pointer
            // comparison per key, and the row is rewound if any of them fails.
            let row_start = output.len();
            let fast = selection.is_none() && row_dict.len() == headers.len() && {
                let mut ok = true;
                for (col, (key, value)) in row_dict.iter().enumerate() {
                    if !header_keys.get(col).is_some_and(|k| k.is(&key)) {
                        ok = false;
                        break;
                    }
                    if col > 0 {
                        output.push(delim_byte);
                    }
                    let cached = col_types[col];
                    let loc = Loc::Record {
                        index,
                        key: &headers[col],
                    };
                    let mut sink = CsvCell::new(output, delim_byte, sanitize_formulas, reps, loc);
                    let detected = write_cell(&value, cached, &mut sink)
                        .map_err(|e| located(e, &value, || loc))?;
                    if let Some(detected) = detected {
                        if col_types[col] == ColType::Unknown {
                            col_types[col] = detected;
                        }
                    }
                }
                ok
            };
            if fast {
                end_csv_row(output, row_start, headers.len());
                target.row_done(output)?;
                continue;
            }
            output.truncate(row_start);

            // Otherwise walk the header and look each column up by name, so a
            // reordered record still lands in the right fields and an extra key
            // cannot lengthen the line.
            let mut matched = 0usize;
            for (col, name) in headers.iter().enumerate() {
                if col > 0 {
                    output.push(delim_byte);
                }
                let loc = Loc::Record { index, key: name };
                let mut sink = CsvCell::new(output, delim_byte, sanitize_formulas, reps, loc);
                // A missing key is a missing value, keeping the field count.
                if let Some(value) = row_dict.get_item(name)? {
                    matched += 1;
                    let cached = col_types.get(col).copied().unwrap_or(ColType::Unknown);
                    let detected = write_cell(&value, cached, &mut sink)
                        .map_err(|e| located(e, &value, || loc))?;
                    if let Some(detected) = detected {
                        if col_types[col] == ColType::Unknown {
                            col_types[col] = detected;
                        }
                    }
                } else {
                    sink.write_none()?;
                }
            }
            // Header names are unique, so more keys than matches means one has
            // no column. With `columns` the header is a chosen subset and the
            // rest are dropped on purpose.
            if selection.is_none() && matched != row_dict.len() {
                return Err(unknown_column(row_dict, &headers, index));
            }
            end_csv_row(output, row_start, headers.len());
            target.row_done(output)?;
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn write_csv_via_arrow(
    records: &Py<PyAny>,
    py: Python,
    dataframe: bool,
    target: &mut CsvSink,
    output: &mut Vec<u8>,
    delim: u8,
    sanitize: bool,
    columns: Option<&Vec<String>>,
    header: bool,
    reps: NumReps<'_>,
) -> PyResult<()> {
    // An export failure (pyarrow raises ArrowInvalid, a ValueError, for a
    // mixed object column) is a quirk of this path: the caller retries the
    // slower one only for errors that are not ValueError. MemoryError,
    // OSError and anything that is not an `Exception` pass through as
    // raised, so the caller does not retry them, and so does every error
    // when no retry would follow.
    let retry = dataframe && target.can_restart();
    let reader = crate::arrow_ffi::stream_to_reader(records, py).map_err(|e| {
        if retry
            && e.is_instance_of::<pyo3::exceptions::PyException>(py)
            && !e.is_instance_of::<pyo3::exceptions::PyMemoryError>(py)
            && !e.is_instance_of::<pyo3::exceptions::PyOSError>(py)
        {
            PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(e.to_string())
        } else {
            e
        }
    })?;
    let schema = reader.schema();
    let headers: Vec<String> = schema.fields().iter().map(|f| f.name().clone()).collect();
    let indices =
        crate::arrow_writer::select_data_columns(records.bind(py), &schema, columns, &[])?;
    // Raises ValueError, which the caller does not retry on the slower paths.
    crate::arrow_writer::check_schema(&schema, indices.as_deref())?;
    if crate::arrow_writer::check_object_timestamps(
        records.bind(py),
        &schema,
        indices.as_deref(),
        crate::datetime::iso_range_err,
    )? || object_decimals(records.bind(py), &schema, indices.as_deref())?
    {
        // Not a ValueError, so the caller writes the frame column by column,
        // unless the target cannot be rewound.
        return Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(
            "pyarrow would export a value of this DataFrame wrongly, and the target \
             cannot be rewound to write it column by column",
        ));
    }
    let headers = apply_selection(headers, indices.as_ref());
    refuse_no_columns(&headers, columns)?;
    if header {
        write_csv_row_strings(output, &headers, delim, sanitize);
    }

    // A frame built in one go is often a single batch, so the chunking has
    // to happen per row inside it, not per batch.
    let mut row_done = |out: &mut Vec<u8>| target.row_done(out);
    for batch_result in reader {
        let batch = batch_result.map_err(crate::arrow_ffi::batch_read_err)?;
        // Projection is an Arc clone per column, so the zero-copy path stays
        // zero-copy.
        let batch = match &indices {
            Some(ix) => batch
                .project(ix)
                .map_err(crate::arrow_ffi::batch_read_err)?,
            None => batch,
        };
        crate::arrow_writer::write_arrow_batch_csv(
            output,
            &batch,
            delim,
            sanitize,
            reps,
            &mut row_done,
        )?;
    }
    Ok(())
}

/// Whether a selected column is a pandas object column of `Decimal`s.
/// pyarrow exports one at the largest scale among its values, so `2.5` next
/// to `1.10` would read `2.50`; written column by column, each value keeps its
/// own digits, as in records.
fn object_decimals(
    frame: &Bound<'_, PyAny>,
    schema: &arrow_schema::Schema,
    indices: Option<&[usize]>,
) -> PyResult<bool> {
    let fields = schema.fields();
    let decimal = |i: &usize| {
        matches!(
            fields[*i].data_type(),
            arrow_schema::DataType::Decimal32(..)
                | arrow_schema::DataType::Decimal64(..)
                | arrow_schema::DataType::Decimal128(..)
                | arrow_schema::DataType::Decimal256(..)
        )
    };
    let all: Vec<usize> = (0..fields.len()).collect();
    let selected = indices.unwrap_or(&all);
    if !selected.iter().any(decimal) || !crate::dataframe::is_pandas_frame(frame)? {
        return Ok(false);
    }
    let dtypes = frame.getattr("dtypes")?.getattr("iloc")?;
    for i in selected.iter().filter(|i| decimal(i)) {
        let kind = dtypes.get_item(*i)?.getattr("kind")?;
        if kind.extract::<String>()? == "O" {
            return Ok(true);
        }
    }
    Ok(false)
}

/// A pandas or numpy float dtype of 32 bits or fewer, or polars `Float32` or
/// `Float16`.
fn is_single_float(dtype: &Bound<'_, PyAny>) -> bool {
    if let (Ok(kind), Ok(size)) = (dtype.getattr("kind"), dtype.getattr("itemsize")) {
        return kind.extract::<String>().is_ok_and(|k| k == "f")
            && size.extract::<usize>().is_ok_and(|n| n <= 4);
    }
    dtype
        .str()
        .is_ok_and(|s| matches!(s.to_str(), Ok("Float32" | "Float16")))
}

fn write_csv_row_strings(output: &mut Vec<u8>, values: &[String], delim: u8, sanitize: bool) {
    let row_start = output.len();
    for (i, val) in values.iter().enumerate() {
        if i > 0 {
            output.push(delim);
        }
        write_csv_escaped_guarded(output, val, delim, sanitize);
    }
    end_csv_row(output, row_start, values.len());
}

/// ISO-8601, as `datetime.isoformat()` writes it: microseconds only when
/// there are some, and the UTC offset when the value is aware, so that the
/// text names one instant rather than a wall-clock time in an unknown zone.
///
/// A pandas `Timestamp` in year 0 is written through [`emit_shifted`]; any
/// other year its fields cannot hold raises. See
/// [`crate::datetime::true_year`].
fn emit_datetime(output: &mut Vec<u8>, dt: &Bound<PyDateTime>) -> PyResult<()> {
    let year = dt.get_year();
    if !crate::datetime::is_builtin_date(dt.as_any())
        && crate::datetime::true_year(dt.as_any(), year)? != year
    {
        // The caller knows where the value came from and says so through
        // `located`, which also rebuilds any error raised for this value.
        return emit_shifted(output, dt, Loc::Unknown, false);
    }
    emit_datetime_fields(output, dt, year as u32)
}

/// [`emit_datetime`] with the year given, the other fields read from `dt`.
fn emit_datetime_fields(output: &mut Vec<u8>, dt: &Bound<PyDateTime>, year: u32) -> PyResult<()> {
    crate::csv_text::write_iso_date(
        output,
        year,
        u32::from(dt.get_month()),
        u32::from(dt.get_day()),
    );
    output.push(b'T');
    crate::csv_text::write_iso_time(
        output,
        u32::from(dt.get_hour()),
        u32::from(dt.get_minute()),
        u32::from(dt.get_second()),
        dt.get_microsecond() * 1_000 + extra_nanos(dt),
    );
    // Naive values, the common case, stop at a pointer check.
    if dt.get_tzinfo().is_some() {
        emit_utc_offset(output, &dt.call_method0("utcoffset")?)?;
    }
    Ok(())
}

/// The nanoseconds past the microsecond a pandas `Timestamp` carries, which
/// its `datetime` fields leave out. The Arrow path writes all nine digits.
fn extra_nanos(dt: &Bound<PyDateTime>) -> u32 {
    if crate::datetime::is_builtin_date(dt.as_any()) {
        return 0;
    }
    dt.getattr(pyo3::intern!(dt.py(), "nanosecond"))
        .and_then(|ns| ns.extract::<u32>())
        .map_or(0, |ns| ns % 1_000)
}

/// A datetime whose year (in UTC with `utc`) lies outside the years 1 to
/// 9999, which no `datetime` can hold and which a `Timestamp` holds with a
/// placeholder in its fields. It is moved 400 years, a whole Gregorian cycle,
/// so every month and leap day falls the same; converted; and written with
/// the year moved back. Year 0 is written, as the Arrow path writes it from a
/// `datetime64` column; any other year outside 0 to 9999 is refused.
#[cold]
#[inline(never)]
fn emit_shifted(
    output: &mut Vec<u8>,
    dt: &Bound<PyDateTime>,
    loc: Loc<'_>,
    utc: bool,
) -> PyResult<()> {
    let py = dt.py();
    let note = if crate::datetime::is_builtin_date(dt.as_any()) {
        ""
    } else {
        crate::datetime::WRONG_YEAR_NOTE
    };
    let year = crate::datetime::true_year(dt.as_any(), dt.get_year())?;
    // Past 9999 a naive value has no output, as on the Arrow path. With
    // `utc` the year it is written in decides; `replace` reaches it from
    // 400 years back.
    if year > 9999 && !(utc && year < 10400) {
        let iso = crate::datetime::iso_text(dt.as_any());
        return Err(crate::datetime::iso_range_err(loc, &iso, note));
    }
    let shift = if year < 5000 { 400 } else { -400 };
    let kwargs = pyo3::types::PyDict::new(py);
    kwargs.set_item("year", year + shift)?;
    let mut moved = dt.call_method("replace", (), Some(&kwargs))?;
    if utc {
        moved = moved.call_method1("astimezone", (PyTzInfo::utc(py)?,))?;
    }
    let moved = moved.cast::<PyDateTime>()?;
    let out_year = crate::datetime::true_year(moved.as_any(), moved.get_year())? - shift;
    if !(0..=9999).contains(&out_year) {
        let iso = crate::datetime::iso_text(moved.as_any());
        // The fields after the year, without the `+00:00` every UTC value
        // carries, as the Arrow path shows it.
        let rest = iso.get(4..).unwrap_or_default();
        let rest = rest.strip_suffix("+00:00").unwrap_or(rest);
        let value = if out_year < 0 {
            format!("-{:04}{rest}", -out_year)
        } else {
            format!("+{out_year}{rest}")
        };
        return Err(crate::datetime::iso_range_err(loc, &value, note));
    }
    emit_datetime_fields(output, moved, out_year as u32)
}

/// The same for a `datetime.time`.
fn emit_time(output: &mut Vec<u8>, t: &Bound<PyTime>) -> PyResult<()> {
    crate::csv_text::write_iso_time(
        output,
        u32::from(t.get_hour()),
        u32::from(t.get_minute()),
        u32::from(t.get_second()),
        t.get_microsecond() * 1_000,
    );
    if t.get_tzinfo().is_some() {
        emit_utc_offset(output, &t.call_method0("utcoffset")?)?;
    }
    Ok(())
}

/// Append `+HH:MM` (with `:SS` when the offset has seconds, and `.ffffff` when
/// it has microseconds) for the result of
/// `utcoffset()`. `None` — a tzinfo that declines to give an offset — adds
/// nothing, which is also what `isoformat()` does.
fn emit_utc_offset(output: &mut Vec<u8>, offset: &Bound<PyAny>) -> PyResult<()> {
    let Ok(delta) = offset.cast::<PyDelta>() else {
        return Ok(());
    };
    let total = i64::from(delta.get_days()) * 86_400 + i64::from(delta.get_seconds());
    let micros = delta.get_microseconds();
    if micros == 0 {
        crate::csv_text::write_iso_offset(output, total);
    } else {
        // `+01:00:00.000005`, as `isoformat()` writes it.
        let all = total * 1_000_000 + i64::from(micros);
        output.push(if all < 0 { b'-' } else { b'+' });
        let abs = all.unsigned_abs();
        let secs = (abs / 1_000_000) as u32;
        output.extend_from_slice(
            format!(
                "{:02}:{:02}:{:02}.{:06}",
                secs / 3600,
                secs % 3600 / 60,
                secs % 60,
                abs % 1_000_000
            )
            .as_bytes(),
        );
    }
    Ok(())
}

fn emit_date(output: &mut Vec<u8>, d: &Bound<PyDate>) {
    crate::csv_text::write_iso_date(
        output,
        d.get_year() as u32,
        u32::from(d.get_month()),
        u32::from(d.get_day()),
    );
}

/// [`CellWriter`] sink that appends one Python scalar to a CSV byte buffer.
/// The type-detection order lives in [`crate::value_cascade`]; this only encodes the
/// per-type CSV serialization (and the optional formula-injection guard for
/// strings).
///
/// A value it cannot write raises without saying where it came from; the
/// caller adds that with [`crate::datetime::located`], on the error path only.
struct CsvCell<'a> {
    output: &'a mut Vec<u8>,
    delim: u8,
    sanitize: bool,
    reps: NumReps<'a>,
    /// Where the value came from, for a refusal's message.
    loc: Loc<'a>,
    /// Write an aware datetime as UTC, as the Arrow path writes a DataFrame
    /// column, rather than in its own offset.
    utc: bool,
    /// The value comes from a 32- or 16-bit float column; see
    /// [`crate::csv_text::write_csv_float`].
    single: bool,
}

impl<'a> CsvCell<'a> {
    fn new(
        output: &'a mut Vec<u8>,
        delim: u8,
        sanitize: bool,
        reps: NumReps<'a>,
        loc: Loc<'a>,
    ) -> Self {
        CsvCell {
            output,
            delim,
            sanitize,
            reps,
            loc,
            utc: false,
            single: false,
        }
    }
}

impl CellWriter for CsvCell<'_> {
    fn loc(&self) -> Loc<'_> {
        self.loc
    }
    fn write_none(&mut self) -> PyResult<()> {
        // A null is an empty field unless the caller named a representation.
        // That text is the caller's own, not data, so it is not guarded.
        if let Some(text) = self.reps.na {
            write_csv_escaped_guarded(self.output, text, self.delim, false);
        }
        Ok(())
    }

    fn write_str(&mut self, s: &str) -> PyResult<()> {
        write_csv_escaped_guarded(self.output, s, self.delim, self.sanitize);
        Ok(())
    }

    fn write_bool(&mut self, b: bool) -> PyResult<()> {
        self.output
            .extend_from_slice(if b { b"true" } else { b"false" });
        Ok(())
    }

    fn write_float(&mut self, f: f64) -> PyResult<()> {
        crate::csv_text::write_csv_float(self.output, f, self.single, self.delim, self.reps);
        Ok(())
    }

    fn write_int(&mut self, i: &Bound<'_, PyInt>) -> PyResult<()> {
        match i.extract::<i64>() {
            Ok(val) => {
                let mut buf = itoa::Buffer::new();
                self.output.extend_from_slice(buf.format(val).as_bytes());
            }
            // Past i64: Python's own digits, which are exact at any size.
            Err(_) => self.output.extend_from_slice(i.str()?.to_str()?.as_bytes()),
        }
        Ok(())
    }

    fn write_datetime(&mut self, dt: &Bound<'_, PyDateTime>) -> PyResult<()> {
        if self.utc && dt.get_tzinfo().is_some() {
            let offset = match dt.call_method0("utcoffset") {
                Ok(offset) => offset,
                // A zone such as `Asia/Jakarta` cannot give the offset of a
                // `Timestamp` outside the years 1 to 9999.
                Err(_) if crate::datetime::misread_year(dt) => {
                    return emit_shifted(self.output, dt, self.loc, true);
                }
                Err(e) => return Err(e),
            };
            // A tzinfo whose `utcoffset()` is None leaves the value naive.
            if !offset.is_none() {
                let py = dt.py();
                let converted = match dt.call_method1("astimezone", (PyTzInfo::utc(py)?,)) {
                    Ok(converted) => converted,
                    // A built-in datetime cannot leave the years 1 to 9999.
                    Err(e) if e.is_instance_of::<PyOverflowError>(py) => {
                        return emit_shifted(self.output, dt, self.loc, true);
                    }
                    Err(e) => return Err(e),
                };
                // A `Timestamp` can, and keeps a placeholder year in its
                // fields, which `emit_datetime` refuses before writing.
                return emit_datetime(self.output, converted.cast()?).or_else(|e| {
                    if crate::datetime::misread_year(&converted) {
                        emit_shifted(self.output, dt, self.loc, true)
                    } else {
                        Err(e)
                    }
                });
            }
        }
        emit_datetime(self.output, dt)
    }

    fn write_date(&mut self, d: &Bound<'_, PyDate>) -> PyResult<()> {
        emit_date(self.output, d);
        Ok(())
    }

    fn write_time(&mut self, t: &Bound<'_, PyTime>) -> PyResult<()> {
        emit_time(self.output, t)
    }

    /// `str()` of a Decimal is its exact text, so `Decimal(text)` reads back
    /// the same value, trailing zeros and exponent included: `1.10` stays
    /// `1.10`. NaN and the infinities take `na_rep` and `inf_value`, as a
    /// float's do.
    fn write_decimal(&mut self, d: &Bound<'_, PyAny>) -> PyResult<()> {
        let text = d.str()?;
        let text = text.to_str()?;
        // Covers `NaN`, `-NaN`, `sNaN` and `-sNaN`.
        if text.ends_with("NaN") {
            return self.write_float(f64::NAN);
        }
        if text.ends_with("Infinity") {
            let inf = if text.starts_with('-') {
                f64::NEG_INFINITY
            } else {
                f64::INFINITY
            };
            return self.write_float(inf);
        }
        self.output.extend_from_slice(text.as_bytes());
        Ok(())
    }
}
