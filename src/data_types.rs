//! How an incoming Python object is classified into a write path.
//!
//! Detection is by duck-typing, and the order matters: it runs cheapest and
//! most specific first. Anything exposing `__arrow_c_stream__` takes the
//! zero-copy Arrow path, including modern pandas and polars. Polars is checked
//! before pandas because a polars frame has `columns` too, so the pandas test
//! would swallow it. Everything unrecognised falls through to Records, which
//! accepts any iterable of dicts.
//!
//! Add a new frame type by inserting its check above `Records`, never below.

use indexmap::IndexMap;
use pyo3::conversion::{FromPyObject, IntoPyObjectExt};
use pyo3::prelude::*;
use pyo3::types::{PyAny, PyBytes, PyDict, PyString};
use pyo3::Borrowed;
use pyo3::Py;

#[derive(Debug)]
pub enum WorksheetData {
    Records(Py<PyAny>),
    ArrowDataFrame(Py<PyAny>),
    PandasDataFrame(Py<PyAny>),
    PolarsDataFrame(Py<PyAny>),
}

impl<'a, 'py> FromPyObject<'a, 'py> for WorksheetData {
    type Error = PyErr;

    fn extract(ob: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        refuse_non_rows(&ob)?;
        crate::arrow_ffi::refuse_arrow_array(&ob)?;
        crate::dataframe::refuse_unsupported_data(&ob)?;
        if ob.hasattr("__arrow_c_stream__")? {
            return Ok(WorksheetData::ArrowDataFrame(ob.into_py_any(ob.py())?));
        }
        if ob.hasattr("schema")? && crate::dataframe::is_polars_frame(&ob)? {
            return Ok(WorksheetData::PolarsDataFrame(ob.into_py_any(ob.py())?));
        }
        if ob.hasattr("columns")? {
            return Ok(WorksheetData::PandasDataFrame(ob.into_py_any(ob.py())?));
        }
        Ok(WorksheetData::Records(ob.into_py_any(ob.py())?))
    }
}

/// Refuse a dict, str or bytes as the data. Each is iterable, so it would
/// otherwise fail on its first item with a message about records.
pub fn refuse_non_rows(ob: &Bound<'_, PyAny>) -> PyResult<()> {
    let message = if ob.is_instance_of::<PyDict>() {
        "a dict is not a list of rows: wrap one row as [row], or pass pandas.DataFrame(...)"
    } else if ob.is_instance_of::<PyString>() || ob.is_instance_of::<PyBytes>() {
        "a str or bytes is not a list of rows: pass a list of dicts, a DataFrame or an \
         Arrow table"
    } else {
        return Ok(());
    };
    Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
        "records: {message}"
    )))
}

/// Row/col offsets used when calling `set_freeze_panes`.
#[derive(Debug, Clone, Copy, Default)]
pub struct FreezePane {
    pub row: Option<u32>,
    pub col: Option<u16>,
}

/// Freeze-pane configuration. `default` applies to every sheet; `per_sheet`
/// overrides by sheet name, `None` meaning no pane for that sheet, as `None`
/// does for every other per-sheet option. Python wire format remains the
/// existing `Dict[str, Dict[str, int]]` with the sentinel key `"general"`.
#[derive(Debug, Clone, Default)]
pub struct FreezePanesConfig {
    pub default: FreezePane,
    pub per_sheet: IndexMap<String, Option<FreezePane>>,
}

impl FreezePanesConfig {
    pub fn resolve(&self, sheet_name: &str) -> FreezePane {
        let mut pane = self.default;
        if let Some(override_pane) = self.per_sheet.get(sheet_name) {
            let Some(override_pane) = override_pane else {
                return FreezePane::default();
            };
            if override_pane.row.is_some() {
                pane.row = override_pane.row;
            }
            if override_pane.col.is_some() {
                pane.col = override_pane.col;
            }
        }
        pane
    }
}

impl<'a, 'py> FromPyObject<'a, 'py> for FreezePanesConfig {
    type Error = PyErr;

    fn extract(ob: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        let dict = ob.cast::<PyDict>()?;
        let mut config = FreezePanesConfig::default();

        for (key, value) in dict.iter() {
            // Warned and skipped, as `warn_unknown_sheet_keys` does for every
            // other per-sheet option.
            let Ok(key) = key.extract::<String>() else {
                crate::errors::warn_py(
                    ob.py(),
                    &format!(
                        "write_worksheets: freeze_panes has a key that is not a str: {}; \
                         sheet keys are sheet names, so it is ignored.",
                        key.repr()?
                    ),
                )?;
                continue;
            };
            if value.is_none() {
                if key != "general" {
                    config.per_sheet.insert(key, None);
                }
                continue;
            }
            let Ok(inner_dict) = value.cast::<PyDict>() else {
                return Err(crate::options::value_err(format!(
                    "freeze_panes['{key}'] must be a dict of 'row' and 'col', or None"
                )));
            };
            let mut pane = FreezePane::default();
            for inner_key in inner_dict.keys().iter() {
                // A non-str key falls through to the unknown-key error.
                let inner_key = match inner_key.extract::<String>() {
                    Ok(k) => k,
                    Err(_) => inner_key.repr()?.to_string(),
                };
                // Extracted at the target width, so an out-of-range value
                // raises instead of wrapping to a different cell.
                let at = || format!("freeze_panes['{key}']");
                match inner_key.as_str() {
                    "row" => pane.row = crate::options::opt(inner_dict, "row").map_err(|e| in_key(inner_dict.py(), e, &at()))?,
                    "col" => pane.col = crate::options::opt(inner_dict, "col").map_err(|e| in_key(inner_dict.py(), e, &at()))?,
                    _ => {
                        return Err(crate::options::value_err(format!(
                            "freeze_panes['{key}']: unknown key '{inner_key}' (expected 'row' or 'col')"
                        )))
                    }
                }
            }
            if key == "general" {
                config.default = pane;
            } else {
                config.per_sheet.insert(key, Some(pane));
            }
        }

        Ok(config)
    }
}

/// Prefix an option error with where it was given.
fn in_key(py: Python, e: PyErr, at: &str) -> PyErr {
    if e.is_instance_of::<pyo3::exceptions::PyValueError>(py) {
        crate::options::value_err(format!("{at}: {}", e.value(py)))
    } else {
        e
    }
}
