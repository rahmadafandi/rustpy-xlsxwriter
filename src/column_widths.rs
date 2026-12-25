//! Explicit column widths, from `column_width` and `column_widths`.

use pyo3::prelude::*;
use pyo3::types::{PyDict, PyList, PyTuple};
use rust_xlsxwriter::Worksheet;

use crate::errors::{warn_py, xlsx_err};

/// Excel's widest column, in characters. The crate caps a wider one itself,
/// but its pixel conversion overflows `u32` above about 6e8.
pub const MAX_COLUMN_WIDTH: f64 = 255.0;

/// `true` if `w` is a usable Excel column width (finite, non-negative).
fn is_valid_width(w: f64) -> bool {
    w.is_finite() && w >= 0.0
}

/// A width, or a `ValueError` naming where it was given. A bool, numpy's
/// too, is not a number here.
fn width_of(val: &Bound<'_, PyAny>, at: &str) -> PyResult<f64> {
    let number = (!crate::options::is_bool(val))
        .then(|| val.extract().ok())
        .flatten();
    number.ok_or_else(|| {
        let name = val
            .get_type()
            .name()
            .map(|n| n.to_string())
            .unwrap_or_default();
        crate::options::value_err(format!(
            "{at} has the wrong type: expected a number, not {name}"
        ))
    })
}

/// Apply explicit column widths AFTER `autofit()` so they override it.
///
/// `uniform` (from `column_width`) sets every column as a base layer;
/// `spec` (from `column_widths`) then overrides individual columns —
/// a dict keyed by header name, or a positional list where `None` leaves a
/// column alone. Unknown names,
/// out-of-range list indices, and invalid widths emit a `UserWarning`
/// and are skipped. An unsupported `spec` type raises `ValueError`.
pub fn apply_column_widths(
    worksheet: &mut Worksheet,
    headers: &[String],
    uniform: Option<f64>,
    spec: Option<&Bound<'_, PyAny>>,
    py: Python,
) -> PyResult<()> {
    let ncols = headers.len() as u16;
    let sheet = worksheet.name().to_string();

    if let Some(w) = uniform {
        if is_valid_width(w) {
            if ncols > 0 {
                worksheet
                    .set_column_range_width(0, ncols - 1, w.min(MAX_COLUMN_WIDTH))
                    .map_err(xlsx_err)?;
            }
        } else {
            warn_py(
                py,
                &format!("column_width on sheet '{sheet}': invalid width {w}, skipped"),
            )?;
        }
    }

    let Some(spec) = spec else {
        return Ok(());
    };

    if let Ok(dict) = spec.cast::<PyDict>() {
        for (key, val) in dict.iter() {
            let name = crate::options::key_str(&key, "column_widths")?;
            let width = width_of(&val, &format!("column_widths['{name}']"))?;
            match headers.iter().position(|h| h == &name) {
                Some(idx) if is_valid_width(width) => {
                    worksheet
                        .set_column_width(idx as u16, width.min(MAX_COLUMN_WIDTH))
                        .map_err(xlsx_err)?;
                }
                Some(_) => warn_py(
                    py,
                    &format!("column_widths on sheet '{sheet}': invalid width {width} for '{name}', skipped"),
                )?,
                None => warn_py(
                    py,
                    &format!("column_widths on sheet '{sheet}': unknown column '{name}', skipped"),
                )?,
            }
        }
    } else if spec.cast::<PyList>().is_ok() || spec.cast::<PyTuple>().is_ok() {
        for (idx, item) in spec.try_iter()?.enumerate() {
            let item = item?;
            if idx >= headers.len() {
                warn_py(
                    py,
                    &format!("column_widths on sheet '{sheet}': index {idx} out of range ({ncols} columns), skipped"),
                )?;
                continue;
            }
            // Leaves the column as it is, as in `column_formats`.
            if item.is_none() {
                continue;
            }
            let width = width_of(&item, &format!("column_widths[{idx}]"))?;
            if is_valid_width(width) {
                worksheet
                    .set_column_width(idx as u16, width.min(MAX_COLUMN_WIDTH))
                    .map_err(xlsx_err)?;
            } else {
                warn_py(
                    py,
                    &format!("column_widths on sheet '{sheet}': invalid width {width} at index {idx}, skipped"),
                )?;
            }
        }
    } else {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "column_widths must be a dict (by column name) or a list or tuple (positional)",
        ));
    }

    Ok(())
}
