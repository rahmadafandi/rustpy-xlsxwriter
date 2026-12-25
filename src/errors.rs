//! Errors and warnings raised to Python, and the Excel limits they name.

use pyo3::prelude::*;
use rust_xlsxwriter::XlsxError;

/// Map a crate error to the Python exception that matches its cause.
///
/// `IoError` and `TempFileError` are filesystem problems, so `OSError`.
/// `NameReused` is a table or defined name the caller gave twice, so
/// `ValueError`; it only surfaces at save, when every name is known. So is a
/// string, merge, outline level or cell position past what Excel allows,
/// without the "Excel write error" prefix, since nothing failed to write.
/// Anything else Excel refuses is a `RuntimeError`.
pub fn xlsx_err(e: XlsxError) -> PyErr {
    let mut message = format!("Excel write error: {e}");
    // An unnamed table is named Table1, Table2, ... in workbook order, which
    // a name the caller gave can clash with without being given twice.
    if let XlsxError::NameReused(name) = &e {
        // The crate compares names ignoring case.
        let auto = name.len() > 5
            && name.is_char_boundary(5)
            && name[..5].eq_ignore_ascii_case("table")
            && name[5..].bytes().all(|b| b.is_ascii_digit());
        if auto {
            message.push_str(
                " A table without a 'name' is named Table1, Table2, ... in workbook \
                 order, so this may be such an automatic name; give the tables names \
                 that differ from it.",
            );
        }
    }
    match e {
        XlsxError::IoError(ref io) => crate::atomic_file::os_err(io, message),
        XlsxError::TempFileError(..) => PyErr::new::<pyo3::exceptions::PyIOError, _>(message),
        // Each of these is an option value the crate refused: a chart, rule
        // or validation setting, a link, an image's bytes, or a parameter
        // such as a defined name's sheet scope, which only surfaces at save.
        XlsxError::NameReused(_)
        | XlsxError::ChartError(_)
        | XlsxError::ConditionalFormatError(_)
        | XlsxError::DataValidationError(_)
        | XlsxError::UnknownUrlType(_)
        | XlsxError::UnknownImageType
        | XlsxError::ImageDimensionError
        | XlsxError::ParameterError(_)
        | XlsxError::SparklineError(_) => crate::options::value_err(message),
        // A cell, merge or outline level the caller asked for that Excel
        // cannot hold: the data's limit, not a failed write.
        XlsxError::MaxStringLengthExceeded
        | XlsxError::MergeRangeSingleCell
        | XlsxError::MergeRangeOverlaps(..)
        | XlsxError::RowColumnLimitError
        | XlsxError::MaxGroupLevelExceeded => crate::options::value_err(e.to_string()),
        _ => PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(message),
    }
}

/// Excel's last row and column, 0-based.
pub(crate) const LAST_ROW: u32 = 1_048_575;
pub(crate) const LAST_COL: usize = 16_383;

/// The error for a data row past Excel's last row, naming the sheet and the
/// record. The crate's own error says only that some row or column is out of
/// range, which leaves a multi-sheet caller guessing.
pub(crate) fn row_limit_err(
    worksheet: &rust_xlsxwriter::Worksheet,
    row: u32,
    first_data_row: u32,
) -> PyErr {
    // Counted from 0, as every other error naming a record is: it is the
    // record's index in the list.
    let record = row.saturating_sub(first_data_row);
    crate::options::value_err(format!(
        "sheet '{}': record {record} would go on row {}, past Excel's \
         last row ({}). This sheet has room for {} records below its header; split the \
         data across sheets.",
        worksheet.name(),
        row as u64 + 1,
        LAST_ROW as u64 + 1,
        (LAST_ROW + 1).saturating_sub(first_data_row),
    ))
}

/// Refuse more columns than Excel has, naming the sheet.
pub(crate) fn check_column_count(
    worksheet: &rust_xlsxwriter::Worksheet,
    headers: &[String],
) -> PyResult<()> {
    if headers.len() > LAST_COL + 1 {
        return Err(crate::options::value_err(format!(
            "sheet '{}' has {} columns, past Excel's limit of {}.",
            worksheet.name(),
            headers.len(),
            LAST_COL + 1,
        )));
    }
    Ok(())
}

/// The error for an aware timestamp column that could not be converted to
/// its local wall clock: an Arrow stream that is not a polars or pandas
/// DataFrame. Writing its UTC time would show a different hour than the
/// data does.
pub(crate) fn aware_column_err(aware: &[(String, String)]) -> PyErr {
    let (name, zone) = &aware[0];
    crate::options::value_err(format!(
        "column '{name}' is timezone-aware ({zone}). Excel has no timezone, so an aware \
         datetime is written as its local wall clock; a polars or pandas DataFrame is \
         converted automatically, but this Arrow stream cannot be. Drop the zone first, \
         keeping the local time (for a pyarrow table, pyarrow.compute.local_timestamp), \
         or pass a DataFrame."
    ))
}

/// Where a value came from, for an error message about it.
#[derive(Clone, Copy, Debug)]
pub enum Loc<'a> {
    /// A dict in a list of records, and the key it was under.
    Record { index: usize, key: &'a str },
    /// A DataFrame column.
    Column(&'a str),
    /// Not known where the error was raised; [`crate::datetime::located`] fills it in.
    Unknown,
}

impl std::fmt::Display for Loc<'_> {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Loc::Record { index, key } => write!(f, "record {index}, key '{key}'"),
            Loc::Column(name) => write!(f, "column '{name}'"),
            Loc::Unknown => write!(f, "a value"),
        }
    }
}

/// Name where an over-long string came from. The crate's error names no
/// cell, and counting characters on every write would tax the hot path, so
/// the length is only looked at once a write has failed.
#[cold]
pub fn string_err(err: PyErr, val: &str, loc: Loc<'_>) -> PyErr {
    check_text(val, loc).err().unwrap_or(err)
}

/// Refuse a string past Excel's 32,767 characters per cell, naming `at`.
/// For text outside the data, checked once as it is read.
pub fn check_text(val: &str, at: impl std::fmt::Display) -> PyResult<()> {
    if val.len() <= 32_767 || val.chars().count() <= 32_767 {
        return Ok(());
    }
    Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
        "{at}: a string of {} characters is past Excel's limit of 32,767 per cell. \
         Shorten it, or split it across cells.",
        val.chars().count()
    )))
}

/// Whether `e` must reach the caller as raised rather than send a write down
/// a slower path: Ctrl-C, `SystemExit` and running out of memory are never a
/// quirk of the path that saw them.
pub fn must_propagate(py: Python, e: &PyErr) -> bool {
    !e.is_instance_of::<pyo3::exceptions::PyException>(py)
        || e.is_instance_of::<pyo3::exceptions::PyMemoryError>(py)
}

/// Emit a Python `UserWarning` from Rust, at the user's line.
///
/// The package's `_warn` skips its own frames, so a warning raised while
/// `FastExcel.save()` runs points at the user's code too, not at the
/// package's call into Rust.
pub fn warn_py(py: Python, msg: &str) -> PyResult<()> {
    match py
        .import(pyo3::intern!(py, "rustpy_xlsxwriter"))
        .and_then(|m| m.getattr(pyo3::intern!(py, "_warn")))
    {
        Ok(warn) => warn.call1((msg,))?,
        Err(_) => py.import("warnings")?.call_method1("warn", (msg,))?,
    };
    Ok(())
}

/// A polars column that could not be read as Python values (a date outside
/// the years 1 to 9999 nested in a list or struct, say), as a `ValueError`
/// naming the column. polars raises `ValueError` or `OverflowError`, or
/// aborts with a `PanicException`, which `except Exception` would not catch.
pub fn polars_read_err(err: PyErr, column: &str) -> PyErr {
    let wrap = Python::attach(|py| {
        err.is_instance_of::<pyo3::exceptions::PyValueError>(py)
            || err.is_instance_of::<pyo3::exceptions::PyOverflowError>(py)
            || err.get_type(py).name().is_ok_and(|n| n == "PanicException")
    });
    if !wrap {
        return err;
    }
    crate::options::value_err(format!(
        "column '{column}' could not be read value by value: {}",
        crate::options::message(&err)
    ))
}

/// The xlsx writer's wording for a record that is not a dict.
pub(crate) fn not_a_dict(index: usize, row: &Bound<'_, PyAny>) -> PyErr {
    let name = row
        .get_type()
        .name()
        .map_or_else(|_| "?".into(), |n| n.to_string());
    PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
        "record {index}: items in records must be dictionaries, not {name}"
    ))
}

/// The xlsx writer's wording for a record key that is not a str.
pub(crate) fn key_not_str(index: usize, key: &Bound<'_, PyAny>) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
        "record {index}: keys must be strings, not {}",
        key.repr().map_or_else(|_| "?".into(), |r| r.to_string())
    ))
}
