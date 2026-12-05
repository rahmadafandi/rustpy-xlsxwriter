use pyo3::prelude::*;

/// Why `name` is not a valid Excel sheet name, or `None` when it is. Excel
/// counts the 31 in UTF-16 units, so an emoji takes two.
fn sheet_name_error(name: &str) -> Option<&'static str> {
    if name.is_empty() {
        Some("cannot be empty")
    } else if name.encode_utf16().count() > 31 {
        Some("must be at most 31 characters (an emoji counts as two)")
    } else if name.contains(['[', ']', ':', '*', '?', '/', '\\']) {
        Some("cannot contain [ ] : * ? / \\")
    } else if name.contains('\0') {
        Some("cannot contain a NUL character")
    } else if name.starts_with('\'') || name.ends_with('\'') {
        Some("cannot start or end with an apostrophe")
    } else {
        None
    }
}

// Not a `///` doc comment: pyo3 turns those into `__doc__`, which then
// shadows the richer stub entry in `rustpy_xlsxwriter.pyi` — the one
// mypy, IDEs and the docs site all read. Keep the prose in one place.
#[pyfunction]
pub fn validate_sheet_name(name: &str) -> bool {
    sheet_name_error(name).is_none()
}

/// Validate a sheet name or return a `PyValueError` with a consistent message.
pub fn ensure_valid_sheet_name(name: &str) -> PyResult<()> {
    match sheet_name_error(name) {
        None => Ok(()),
        Some(reason) => Err(crate::options::value_err(format!(
            "Invalid sheet name '{}': a sheet name {reason}",
            name.replace('\0', "\\0")
        ))),
    }
}

/// Refuse a pandas or polars object that is not a DataFrame (a `Series`, a
/// `LazyFrame`) with a `TypeError`; see `_timezones.refuse_unsupported`.
pub fn refuse_unsupported_data(data: &Bound<'_, PyAny>) -> PyResult<()> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = data.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("refuse_unsupported")?
            .unbind())
    })?;
    helper.call1(py, (data,))?;
    Ok(())
}

/// Refuse a polars date outside the years 1 to 9999 in the columns at
/// `positions`, which the column-by-column paths cannot read; see
/// `_timezones.refuse_polars_far_years`.
pub fn refuse_polars_far_years(frame: &Bound<'_, PyAny>, positions: &[usize]) -> PyResult<()> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = frame.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("refuse_polars_far_years")?
            .unbind())
    })?;
    helper.call1(py, (frame, positions.to_vec()))?;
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
        crate::data_validation::message(&err)
    ))
}

/// `true` for a pandas DataFrame; see `_timezones.frame_kind`.
pub fn is_pandas_frame(data: &Bound<'_, PyAny>) -> PyResult<bool> {
    let py = data.py();
    let kind = py
        .import("rustpy_xlsxwriter._timezones")?
        .getattr("frame_kind")?
        .call1((data,))?;
    kind.eq("pandas")
}

/// `true` for a frame read the polars way, by `get_column`. A pandas frame
/// (`_timezones.frame_kind`) never is: it shows its columns as attributes, so
/// a column named `get_column` would pass the attribute test.
pub fn is_polars_frame(data: &Bound<'_, PyAny>) -> PyResult<bool> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = data.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("frame_kind")?
            .unbind())
    })?;
    Ok(!helper.call1(py, (data,))?.bind(py).eq("pandas")? && data.hasattr("get_column")?)
}
