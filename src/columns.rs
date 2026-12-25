//! Choosing the data columns to write, from a `columns` list.

use pyo3::prelude::*;
use std::collections::{HashMap, HashSet};

/// Refuse data whose columns repeat a name.
///
/// Two columns under one header make every option keyed by column name
/// ambiguous, the same reason `append_formula_headers` refuses a formula
/// column that repeats a data column. A pandas frame is worse than ambiguous:
/// `df["a"]` returns a DataFrame rather than a Series when `a` appears twice,
/// so the Excel writer used to fail with `AttributeError: 'DataFrame' object
/// has no attribute 'tolist'` from inside the column loop.
pub fn reject_duplicate_headers(headers: &[String]) -> PyResult<()> {
    let mut seen: HashSet<&str> = HashSet::with_capacity(headers.len());
    for header in headers {
        if !seen.insert(header.as_str()) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "the data has two columns named '{header}'. Two columns with one header make \
                 every option keyed by column name ambiguous; rename one before writing."
            )));
        }
    }
    Ok(())
}

/// Refuse a `columns` list that names a column twice: it would write the
/// column twice under one header, which makes every option keyed by column
/// name ambiguous.
pub fn refuse_repeats(names: &[String]) -> PyResult<()> {
    let mut seen = HashSet::with_capacity(names.len());
    for name in names {
        if !seen.insert(name.as_str()) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "columns: '{name}' is listed more than once"
            )));
        }
    }
    Ok(())
}

/// The `columns` argument as names. A str is refused: iterated, it would
/// read as one column per character.
pub fn extract_names(
    columns: Option<&Bound<'_, PyAny>>,
    what: &str,
) -> PyResult<Option<Vec<String>>> {
    match columns {
        None => Ok(None),
        Some(c) if c.is_none() => Ok(None),
        Some(c) if c.is_instance_of::<pyo3::types::PyString>() => {
            Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                "{what}: a list of column names, not a str"
            )))
        }
        Some(c) => c
            .extract()
            .map(Some)
            .map_err(|e| PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!("{what}: {e}"))),
    }
}

/// The data columns to write, by position, or `None` for all of them.
///
/// An unknown name is an error rather than a warning: `columns` decides the
/// shape of the output, so dropping one quietly would hand back a file that
/// looks complete but is not.
/// `read_only` names columns other options read from, such as note text,
/// which are left out unless `columns` names them.
pub fn select_indices(
    headers: &[String],
    columns: Option<&Vec<String>>,
    read_only: &[&str],
) -> PyResult<Option<Vec<usize>>> {
    reject_duplicate_headers(headers)?;
    let missing = |what: &str, name: &str| {
        PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "{what}: '{name}' is not in the data (available: {})",
            headers.join(", ")
        ))
    };
    let position: HashMap<&str, usize> = headers
        .iter()
        .enumerate()
        .map(|(i, h)| (h.as_str(), i))
        .collect();
    for name in read_only {
        if !position.contains_key(name) {
            return Err(missing("note_columns", name));
        }
    }
    let Some(names) = columns else {
        if read_only.is_empty() {
            return Ok(None);
        }
        return Ok(Some(
            (0..headers.len())
                .filter(|&i| !read_only.contains(&headers[i].as_str()))
                .collect(),
        ));
    };
    refuse_repeats(names)?;
    names
        .iter()
        .map(|name| {
            position
                .get(name.as_str())
                .copied()
                .ok_or_else(|| missing("columns", name))
        })
        .collect::<PyResult<_>>()
        .map(Some)
}

/// Apply a selection to a header list, or hand it back untouched.
pub fn apply_selection(headers: Vec<String>, indices: Option<&Vec<usize>>) -> Vec<String> {
    match indices {
        Some(ix) => ix.iter().map(|&i| headers[i].clone()).collect(),
        None => headers,
    }
}
