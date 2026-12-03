//! How a sheet presents on screen, parsed from a `sheet_view` mapping.
//!
//! Kept apart from [`crate::page_setup`] on purpose: that module is about
//! paper, this one is about the window. Sharing one mapping would put `zoom`
//! next to `margins`, which reads like a mistake.

use pyo3::prelude::*;
use pyo3::types::PyDict;
use rust_xlsxwriter::{Color, Workbook, Worksheet};

use crate::format::parse_color;
use crate::options::{extract_as, value_err};

const KEYS: [&str; 6] = [
    "tab_color",
    "gridlines",
    "zoom",
    "right_to_left",
    "hidden",
    "selected",
];

#[derive(Default)]
pub struct SheetView {
    tab_color: Option<Color>,
    gridlines: Option<bool>,
    zoom: Option<u16>,
    right_to_left: Option<bool>,
    hidden: Option<bool>,
    selected: Option<bool>,
}

impl SheetView {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut view = SheetView::default();
        let Some(spec) = spec else {
            return Ok(view);
        };
        let map = spec
            .cast::<PyDict>()
            .map_err(|_| value_err("sheet_view must be a dict".to_string()))?;

        for (key, value) in map.iter() {
            let name = crate::options::key_str(&key, "sheet_view")?;
            match name.as_str() {
                "tab_color" => {
                    view.tab_color = Some(parse_color(&extract_as::<String>(
                        &value,
                        &name,
                        "sheet_view",
                    )?)?)
                }
                "gridlines" => view.gridlines = Some(extract_as(&value, &name, "sheet_view")?),
                "zoom" => {
                    let zoom: i64 = extract_as(&value, &name, "sheet_view")?;
                    // The crate would drop it with only a line on stderr.
                    if !(10..=400).contains(&zoom) {
                        return Err(value_err(format!(
                            "sheet_view: 'zoom' must be 10 to 400 (percent), not {zoom}"
                        )));
                    }
                    view.zoom = Some(zoom as u16);
                }
                "right_to_left" => {
                    view.right_to_left = Some(extract_as(&value, &name, "sheet_view")?)
                }
                "hidden" => view.hidden = Some(extract_as(&value, &name, "sheet_view")?),
                "selected" => view.selected = Some(extract_as(&value, &name, "sheet_view")?),
                _ => {
                    // A key comes from the programmer, so a misspelled one that
                    // quietly does nothing gives no other signal — same call as
                    // page_setup.
                    return Err(value_err(format!(
                        "sheet_view: unknown key '{name}' (expected one of {})",
                        KEYS.join(", ")
                    )));
                }
            }
        }

        if view.hidden == Some(true) && view.selected == Some(true) {
            return Err(value_err(
                "sheet_view: a sheet cannot be both 'hidden' and 'selected' — \
                 Excel rejects a workbook whose active sheet is hidden"
                    .to_string(),
            ));
        }
        Ok(view)
    }

    pub fn is_hidden(&self) -> bool {
        self.hidden == Some(true)
    }

    pub fn is_selected(&self) -> bool {
        self.selected == Some(true)
    }

    pub fn apply(&self, worksheet: &mut Worksheet) {
        if let Some(color) = self.tab_color {
            worksheet.set_tab_color(color);
        }
        if let Some(on) = self.gridlines {
            worksheet.set_screen_gridlines(on);
        }
        if let Some(zoom) = self.zoom {
            worksheet.set_zoom(zoom);
        }
        if let Some(on) = self.right_to_left {
            worksheet.set_right_to_left(on);
        }
        if let Some(on) = self.hidden {
            worksheet.set_hidden(on);
        }
        if let Some(on) = self.selected {
            worksheet.set_selected(on);
        }
    }
}

/// Choose the sheet Excel opens on, once every sheet exists: the first one
/// `selected`, else the first visible one. Left alone, the crate makes the
/// first sheet active at save, which un-hides a hidden first sheet and,
/// beside another selected sheet, opens Excel with both tabs grouped so an
/// edit lands on each.
pub fn activate_first_visible(
    workbook: &mut Workbook,
    hidden: &[String],
    selected: &[String],
) -> PyResult<()> {
    let sheets = workbook.worksheets_mut();
    let target = sheets
        .iter()
        .position(|s| selected.contains(&s.name()))
        .or_else(|| sheets.iter().position(|s| !hidden.contains(&s.name())));
    match target {
        // No sheets at all: the crate adds a blank one when it saves.
        None if sheets.is_empty() => Ok(()),
        Some(0) => Ok(()),
        Some(index) => {
            sheets[index].set_active(true);
            Ok(())
        }
        None => Err(value_err(
            "sheet_view: every sheet is hidden, and Excel needs one to show".to_string(),
        )),
    }
}
