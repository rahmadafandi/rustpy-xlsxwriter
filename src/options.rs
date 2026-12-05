//! The vocabulary every option mapping shares.
//!
//! Each feature parses its own mapping — `page_setup`, `charts`,
//! `data_validations` and the rest — but they all do the same three things:
//! raise a `ValueError` the same way, read an optional key out of a dict,
//! reject the ones they do not know, and
//! turn a column name into an index or warn that it is not there. Written out
//! per module that was about 120 lines of identical code, and twelve places to
//! forget when any of it changed.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict, PyDictMethods};

/// The `ValueError` every option parser raises.
pub fn value_err(msg: String) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyValueError, _>(msg)
}

/// Read an optional key, extracted to `T`.
///
/// The higher-ranked bounds are what make this generic at all: `extract`
/// borrows from the `Bound` it is called on, and its error type has to be
/// convertible for `?` to work across every `T`.
pub fn opt<'py, T>(map: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    match map.get_item(key)? {
        Some(v) => Ok(Some(v.extract::<T>().map_err(|e| {
            let e: PyErr = e.into();
            // A negative or oversized int is a bad value, not an arithmetic
            // fault, and the bare OverflowError does not say which key.
            if e.is_instance_of::<pyo3::exceptions::PyOverflowError>(map.py()) {
                value_err(format!("'{key}' is out of range: {v}"))
            } else {
                let e = crate::data_validation::message(&e);
                value_err(format!("'{key}' has the wrong type: {e}"))
            }
        })?)),
        None => Ok(None),
    }
}

/// Extract one option value as a `ValueError` naming `what` and `key`, for a
/// wrong type as well as an out-of-range int.
pub fn extract_as<'py, T>(v: &Bound<'py, PyAny>, key: &str, what: &str) -> PyResult<T>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    v.extract::<T>().map_err(|e| {
        let e: PyErr = e.into();
        if e.is_instance_of::<pyo3::exceptions::PyOverflowError>(v.py()) {
            value_err(format!("{what}: '{key}' is out of range: {v}"))
        } else {
            let e = crate::data_validation::message(&e);
            value_err(format!("{what}: '{key}' has the wrong type: {e}"))
        }
    })
}

/// [`opt`], with errors prefixed by `what` (`charts[0]`).
pub fn opt_at<'py, T>(map: &Bound<'py, PyDict>, key: &str, what: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    map.get_item(key)?
        .map(|v| extract_as(&v, key, what))
        .transpose()
}

/// [`crate::format::parse_color`], with the error prefixed by `what`.
pub fn color_at(s: &str, what: &str) -> PyResult<rust_xlsxwriter::Color> {
    crate::format::parse_color(s)
        .map_err(|e| value_err(format!("{what}: {}", crate::data_validation::message(&e))))
}

/// Refuse one dict where a list of dicts is expected: iterating it would
/// walk its keys and complain about the first one.
pub fn refuse_dict(spec: &Bound<'_, PyAny>, what: &str) -> PyResult<()> {
    // An empty dict holds nothing to misread.
    if spec.is_instance_of::<PyDict>() && spec.len()? > 0 {
        return Err(value_err(format!(
            "{what} must be a list of dicts, not a dict; wrap it in a list"
        )));
    }
    Ok(())
}

/// A dict key that has to be a string: an option key or a column name.
pub fn key_str(key: &Bound<'_, PyAny>, what: &str) -> PyResult<String> {
    key.extract().map_err(|_| {
        value_err(format!(
            "{what}: keys must be strings, not {}",
            key.repr().map_or_else(|_| "?".into(), |r| r.to_string())
        ))
    })
}

/// Reject any key the caller's mapping does not recognise.
///
/// A key comes from the programmer, so a misspelled one that quietly does
/// nothing gives no other signal — unlike a column name, which comes from
/// data that varies and only warns.
pub fn reject_unknown_keys(map: &Bound<'_, PyDict>, what: &str, known: &[&str]) -> PyResult<()> {
    for key in map.keys().iter() {
        let name = key_str(&key, what)?;
        if !known.contains(&name.as_str()) {
            return Err(value_err(format!(
                "{what}: unknown key '{name}' (expected one of {})",
                known.join(", ")
            )));
        }
    }
    Ok(())
}

/// Position of `column` in `headers`, or `None` after warning that it is
/// missing.
///
/// Every column-keyed option warns rather than raising here: a rule that
/// cannot be placed costs some shading or a link, not the export.
pub fn column_index(
    headers: &[String],
    column: &str,
    what: &str,
    py: Python,
) -> PyResult<Option<usize>> {
    match headers.iter().position(|h| h == column) {
        Some(idx) => Ok(Some(idx)),
        None => {
            py.import("warnings")?.call_method1(
                "warn",
                (format!("{what}: unknown column '{column}', skipped"),),
            )?;
            Ok(None)
        }
    }
}
