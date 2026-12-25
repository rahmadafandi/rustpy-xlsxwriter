//! Errors and warnings raised to Python, and the Excel limits they name.

use pyo3::prelude::*;
use rust_xlsxwriter::XlsxError;

/// Map a crate error to the Python exception that matches its cause.
///
/// `IoError` and `TempFileError` are filesystem problems, so `OSError`.
/// `NameReused` is a table or defined name the caller gave twice, so
/// `ValueError`; it only surfaces at save, when every name is known. So is a
/// string, merge, sparkline, outline level or cell position past what Excel
/// allows. Anything else Excel refuses is a `RuntimeError`.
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
        // A cell, merge, sparkline or outline level the caller asked for
        // that Excel cannot hold.
        | XlsxError::MaxStringLengthExceeded
        | XlsxError::MergeRangeSingleCell
        | XlsxError::MergeRangeOverlaps(..)
        | XlsxError::SparklineError(_)
        | XlsxError::RowColumnLimitError
        | XlsxError::MaxGroupLevelExceeded => crate::options::value_err(message),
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
    PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
        "Excel write error: sheet '{}': record {record} would go on row {}, past Excel's \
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
        return Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
            "Excel write error: sheet '{}' has {} columns, past Excel's limit of {}.",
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
