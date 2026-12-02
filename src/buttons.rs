//! Buttons that run a macro, from a `buttons` list, placed by row and column
//! like images. The macro lives in the workbook's `vba_project`.

use pyo3::prelude::*;
use pyo3::types::PyDict;
use rust_xlsxwriter::{Button, Worksheet};

use crate::options::{opt, reject_unknown_keys, value_err};
use crate::worksheet::xlsx_err;

const KEYS: [&str; 7] = [
    "caption", "macro", "row", "col", "width", "height", "alt_text",
];

#[derive(Default)]
pub struct Buttons(Vec<(u32, u16, Button)>);

impl Buttons {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Buttons(out));
        };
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
            let name: String = opt(map, "macro")?
                .ok_or_else(|| value_err(format!("{at}: needs 'macro', the macro it runs")))?;
            let mut button = Button::new().set_macro(name);
            if let Some(caption) = opt::<String>(map, "caption")? {
                button = button.set_caption(caption);
            }
            if let Some(w) = opt(map, "width")? {
                button = button.set_width(w);
            }
            if let Some(h) = opt(map, "height")? {
                button = button.set_height(h);
            }
            if let Some(alt) = opt::<String>(map, "alt_text")? {
                button = button.set_alt_text(alt);
            }
            out.push((
                opt(map, "row")?.unwrap_or(0),
                opt(map, "col")?.unwrap_or(0),
                button,
            ));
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
