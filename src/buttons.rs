//! Buttons that run a macro, from a `buttons` list, placed by row and column
//! like images. The macro lives in the workbook's `vba_project`.

use pyo3::prelude::*;
use pyo3::types::PyDict;
use rust_xlsxwriter::{Button, Worksheet};

use crate::errors::xlsx_err;
use crate::options::{opt_at, reject_unknown_keys, value_err};

const KEYS: [&str; 7] = [
    "caption", "macro", "row", "col", "width", "height", "alt_text",
];

/// A button's macro lives in the `vba_project`; without one the file opens
/// with buttons that do nothing.
pub fn warn_without_vba(
    py: Python,
    buttons: Option<&Bound<'_, PyAny>>,
    has_vba: bool,
) -> PyResult<()> {
    // A list, or write_worksheets' dict of lists by sheet: warn only when
    // some list holds a button.
    let any = |b: &Bound<'_, PyAny>| -> PyResult<bool> {
        match b.cast::<PyDict>() {
            Ok(by_sheet) => {
                for (_, list) in by_sheet.iter() {
                    if !list.is_none() && list.is_truthy()? {
                        return Ok(true);
                    }
                }
                Ok(false)
            }
            Err(_) => b.is_truthy(),
        }
    };
    if !has_vba && buttons.map(any).transpose()?.unwrap_or(false) {
        crate::errors::warn_py(
            py,
            "buttons: no vba_project given, so the buttons have no macro to run",
        )?;
    }
    Ok(())
}

#[derive(Default)]
pub struct Buttons(Vec<(u32, u16, Button)>);

impl Buttons {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Buttons(out));
        };
        crate::options::refuse_dict(spec, "buttons")?;
        for (index, item) in spec
            .try_iter()
            .map_err(|_| value_err("buttons must be a list of dicts".to_string()))?
            .enumerate()
        {
            let item = item?;
            let at = format!("buttons[{index}]");
            let map = item
                .cast::<PyDict>()
                .map_err(|_| value_err(format!("{at}: each button must be a dict")))?;
            reject_unknown_keys(map, &at, &KEYS)?;
            let name: String = opt_at(map, "macro", &at)?
                .ok_or_else(|| value_err(format!("{at}: needs 'macro', the macro it runs")))?;
            // Excel writes the button with no macro to run, and clicking it errors.
            if name.trim().is_empty() {
                return Err(value_err(format!("{at}: 'macro' is empty")));
            }
            let mut button = Button::new().set_macro(name);
            if let Some(caption) = opt_at::<String>(map, "caption", &at)? {
                button = button.set_caption(caption);
            }
            let width = crate::charts::size_opt(map, &at, "width", 1)?;
            let height = crate::charts::size_opt(map, &at, "height", 1)?;
            if let Some(w) = width {
                button = button.set_width(w);
            }
            if let Some(h) = height {
                button = button.set_height(h);
            }
            if let Some(alt) = opt_at::<String>(map, "alt_text", &at)? {
                button = button.set_alt_text(alt);
            }
            let (row, col) = (
                crate::options::opt_num_at(map, "row", &at)?.unwrap_or(0),
                crate::options::opt_num_at(map, "col", &at)?.unwrap_or(0),
            );
            crate::charts::check_extent(
                &at,
                row,
                col,
                crate::charts::sized("width", width, 64),
                crate::charts::sized("height", height, 20),
            )?;
            out.push((row, col, button));
        }
        // Keyed by anchor cell in the crate: a second one there replaces the
        // first.
        let mut seen = std::collections::HashMap::new();
        for (index, (row, col, _)) in out.iter().enumerate() {
            if let Some(first) = seen.insert((*row, *col), index) {
                return Err(crate::charts::same_cell(
                    "buttons", first, index, *row, *col,
                ));
            }
        }
        Ok(Buttons(out))
    }

    /// Before the data, like images: a drawing, not a cell write.
    pub fn apply(&self, worksheet: &mut Worksheet) -> PyResult<()> {
        for (row, col, button) in &self.0 {
            worksheet
                .insert_button(*row, *col, button)
                .map_err(xlsx_err)?;
        }
        Ok(())
    }
}
