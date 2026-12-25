//! Choosing the data columns to write, from a `columns` list.

use pyo3::prelude::*;

/// Refuse data whose columns repeat a name.
///
/// Two columns under one header make every option keyed by column name
/// ambiguous, the same reason `append_formula_headers` refuses a formula
/// column that repeats a data column. A pandas frame is worse than ambiguous:
/// `df["a"]` returns a DataFrame rather than a Series when `a` appears twice,
/// so the Excel writer used to fail with `AttributeError: 'DataFrame' object
/// has no attribute 'tolist'` from inside the column loop.
pub fn reject_duplicate_headers(headers: &[String]) -> PyResult<()> {
    let mut seen: std::collections::HashSet<&str> =
        std::collections::HashSet::with_capacity(headers.len());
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
    for name in read_only {
        if !headers.iter().any(|h| h == name) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "note_columns: '{name}' is not in the data (available: {})",
                headers.join(", ")
            )));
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
    let mut indices: Vec<usize> = Vec::with_capacity(names.len());
    for name in names {
        // A repeat would write the column twice under one header, which makes
        // every option keyed by column name ambiguous.
        if names.iter().filter(|n| *n == name).count() > 1 {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "columns: '{name}' is listed more than once"
            )));
        }
        match headers.iter().position(|h| h == name) {
            Some(idx) => indices.push(idx),
            None => {
                return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                    "columns: '{}' is not in the data (available: {})",
                    name,
                    headers.join(", ")
                )))
            }
        }
    }
    Ok(Some(indices))
}

/// Apply a selection to a header list, or hand it back untouched.
pub fn apply_selection(headers: Vec<String>, indices: Option<&Vec<usize>>) -> Vec<String> {
    match indices {
        Some(ix) => ix.iter().map(|&i| headers[i].clone()).collect(),
        None => headers,
    }
}
