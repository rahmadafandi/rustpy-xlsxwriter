//! Cell notes: on header cells from a `notes` mapping, and on each data row
//! from `note_columns`.
//!
//! `notes` is keyed by column name and lands on that column's header, where
//! you explain what a column means without widening it or adding a legend
//! sheet. `note_columns` maps a column to another that holds each row's note
//! text, which is read but not written as a column.
//!
//! A note survives constant-memory mode. It is stored
//! beside the cell data because it feeds the `<row>` span attributes, and
//! that writer omits spans anyway — the note itself, its anchor and the
//! legacy drawing all come out identical either way, so no sheet is taken out
//! of constant memory for one.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{Note, Worksheet};

use crate::format::parse_color;
use crate::options::{column_index, value_err};
use crate::worksheet::xlsx_err;

const KEYS: [&str; 6] = [
    "text",
    "author",
    "width",
    "height",
    "visible",
    "background_color",
];

/// `(column, note)` pairs.
#[derive(Default)]
pub struct Notes(Vec<(String, Note)>);

fn build(value: &Bound<'_, PyAny>, column: &str) -> PyResult<Note> {
    // The short form is just the text, which is what almost every caller
    // wants; the dict form is there for the rest.
    if let Ok(text) = value.extract::<String>() {
        return Ok(Note::new(text).add_author_prefix(false));
    }
    let map = value.cast::<PyDict>().map_err(|_| {
        value_err(format!(
            "notes: '{column}' must be a string or a dict with 'text'"
        ))
    })?;
    for key in map.keys().iter() {
        let name: String = key.extract()?;
        if !KEYS.contains(&name.as_str()) {
            return Err(value_err(format!(
                "notes: unknown key '{name}' for '{column}' (expected one of {})",
                KEYS.join(", ")
            )));
        }
    }
    let text: String = map
        .get_item("text")?
        .ok_or_else(|| value_err(format!("notes: '{column}' needs 'text'")))?
        .extract()?;

    // The author stays in the note's metadata, not as a first line of text.
    let mut note = Note::new(text).add_author_prefix(false);
    if let Some(v) = map.get_item("author")? {
        note = note.set_author(v.extract::<String>()?);
    }
    let at = format!("notes['{column}']");
    let width = crate::charts::size_opt(map, &at, "width", 1)?;
    let height = crate::charts::size_opt(map, &at, "height", 1)?;
    if let Some(v) = width {
        note = note.set_width(v);
    }
    if let Some(v) = height {
        note = note.set_height(v);
    }
    // The box sits beside its header cell, near the top-left corner.
    crate::charts::check_extent(
        &at,
        0,
        0,
        crate::charts::sized("width", width, 128),
        crate::charts::sized("height", height, 74),
    )?;
    if let Some(v) = map.get_item("visible")? {
        note = note.set_visible(v.extract()?);
    }
    if let Some(v) = map.get_item("background_color")? {
        note = note.set_background_color(parse_color(&v.extract::<String>()?)?);
    }
    Ok(note)
}

impl Notes {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Notes(out));
        };
        let map = spec
            .cast::<PyDict>()
            .map_err(|_| value_err("notes must be a dict keyed by column name".to_string()))?;

        for (key, value) in map.iter() {
            let column: String = key.extract()?;
            let note = build(&value, &column)?;
            out.push((column, note));
        }
        Ok(Notes(out))
    }

    /// An unknown column warns and is skipped, like the other column-keyed
    /// options.
    pub fn apply(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        header_row: u32,
        py: Python,
    ) -> PyResult<()> {
        if self.0.is_empty() {
            return Ok(());
        }
        for (column, note) in &self.0 {
            let Some(idx) = column_index(headers, column, "notes", py)? else {
                continue;
            };
            worksheet
                .insert_note(header_row, idx as u16, note)
                .map_err(xlsx_err)?;
        }
        Ok(())
    }
}

/// Per-row notes, `{column: note_column}`: each row's note on `column` is the
/// text in `note_column` on the same row. The note column is read, not
/// written, unless `columns` names it.
#[derive(Default)]
pub struct NoteColumns(Vec<(String, String)>);

impl NoteColumns {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let Some(spec) = spec else {
            return Ok(NoteColumns::default());
        };
        let map = spec.cast::<PyDict>().map_err(|_| {
            value_err("note_columns must be a dict of {column: note column}".to_string())
        })?;
        let mut out = Vec::with_capacity(map.len());
        for (key, value) in map.iter() {
            let pair: (String, String) = (
                key.extract()?,
                value.extract().map_err(|_| {
                    value_err("note_columns values must be column names".to_string())
                })?,
            );
            out.push(pair);
        }
        // A note column is left out of the sheet, so it cannot carry notes.
        if let Some((_, source)) = out.iter().find(|(_, s)| out.iter().any(|(t, _)| t == s)) {
            return Err(value_err(format!(
                "note_columns: '{source}' holds notes, so it is not written and cannot have \
                 notes of its own"
            )));
        }
        Ok(NoteColumns(out))
    }

    /// The columns notes are read from, to leave out of the sheet.
    pub fn sources(&self) -> Vec<&str> {
        self.0.iter().map(|(_, s)| s.as_str()).collect()
    }

    /// `(written column index, note column name)`. A target that is not
    /// written warns and is skipped, like the other column-keyed options.
    pub fn resolve(&self, headers: &[String], py: Python) -> PyResult<Vec<(u16, &str)>> {
        let mut out = Vec::with_capacity(self.0.len());
        for (target, source) in &self.0 {
            if let Some(idx) = column_index(headers, target, "note_columns", py)? {
                out.push((idx as u16, source.as_str()));
            }
        }
        Ok(out)
    }
}

/// Put `text` as a note on a data cell; empty text means no note.
pub fn insert_text(worksheet: &mut Worksheet, row: u32, col: u16, text: &str) -> PyResult<()> {
    if text.is_empty() {
        return Ok(());
    }
    worksheet
        .insert_note(row, col, &Note::new(text).add_author_prefix(false))
        .map_err(xlsx_err)?;
    Ok(())
}

/// A Python value as note text: `None` and NaN mean no note, anything else
/// is its `str()`.
pub fn insert_py(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Bound<'_, PyAny>,
) -> PyResult<()> {
    if value.is_none()
        || value.extract::<f64>().is_ok_and(f64::is_nan)
        || crate::helpers::is_pandas_missing(value)?
    {
        return Ok(());
    }
    insert_text(worksheet, row, col, &value.str()?.to_cow()?)
}
