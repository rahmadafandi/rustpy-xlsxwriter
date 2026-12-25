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

use crate::errors::xlsx_err;
use crate::options::{color_at, column_index, extract_as, key_str, opt_at, value_err};

const KEYS: [&str; 6] = [
    "text",
    "author",
    "width",
    "height",
    "visible",
    "background_color",
];

/// A header note and its box size in pixels, as `charts::sized` gives it.
struct HeaderNote {
    column: String,
    note: Note,
    width: (&'static str, f64),
    height: (&'static str, f64),
}

#[derive(Default)]
pub struct Notes(Vec<HeaderNote>);

/// Excel's cell text limit, less the room the crate keeps for an author
/// prefix, in UTF-16 units as the crate counts.
pub(crate) const MAX_NOTE_LEN: usize = 32_767 - 54;

/// Refuse a note the crate would reject without saying which one, and tell
/// whether there is any text at all: an empty note is skipped, as an empty
/// note column cell is.
pub(crate) fn has_text(text: &str, at: &str) -> PyResult<bool> {
    let len = text.encode_utf16().count();
    if len > MAX_NOTE_LEN {
        return Err(value_err(format!(
            "{at}: the note is {len} characters; Excel allows {MAX_NOTE_LEN}"
        )));
    }
    Ok(len > 0)
}

fn build(value: &Bound<'_, PyAny>, column: &str) -> PyResult<Option<HeaderNote>> {
    let header_note = |note, width, height| HeaderNote {
        column: column.to_string(),
        note,
        width: crate::charts::sized("width", width, 128),
        height: crate::charts::sized("height", height, 74),
    };
    // The short form is just the text, which is what almost every caller
    // wants; the dict form is there for the rest.
    let at = format!("notes['{column}']");
    if let Ok(text) = value.extract::<String>() {
        if !has_text(&text, &at)? {
            return Ok(None);
        }
        return Ok(Some(header_note(
            Note::new(text).add_author_prefix(false),
            None,
            None,
        )));
    }
    let map = value.cast::<PyDict>().map_err(|_| {
        value_err(format!(
            "notes: '{column}' must be a string or a dict with 'text'"
        ))
    })?;
    crate::options::reject_unknown_keys(map, &at, &KEYS)?;
    let text: String = map
        .get_item("text")?
        .ok_or_else(|| value_err(format!("notes: '{column}' needs 'text'")))
        .and_then(|v| extract_as(&v, "text", &at))?;
    if !has_text(&text, &at)? {
        return Ok(None);
    }

    // The author stays in the note's metadata, not as a first line of text.
    let mut note = Note::new(text).add_author_prefix(false);
    if let Some(v) = opt_at::<String>(map, "author", &at)? {
        note = note.set_author(v);
    }
    let width = crate::charts::size_opt(map, &at, "width", 1)?;
    let height = crate::charts::size_opt(map, &at, "height", 1)?;
    if let Some(v) = width {
        note = note.set_width(v);
    }
    if let Some(v) = height {
        note = note.set_height(v);
    }
    if let Some(v) = opt_at::<bool>(map, "visible", &at)? {
        note = note.set_visible(v);
    }
    if let Some(v) = opt_at::<String>(map, "background_color", &at)? {
        note = note.set_background_color(color_at(&v, &at)?);
    }
    Ok(Some(header_note(note, width, height)))
}

/// Where the crate draws the note of cell `(row, col)`: the top-left cell of
/// its box and the pixel offsets into that cell. Mirrors `Note::row`,
/// `Note::col` and the offsets in rust_xlsxwriter's note.rs.
fn note_origin(row: u32, col: u16) -> (u32, u16, f64, f64) {
    const ROW_MAX: u32 = 1_048_576;
    const COL_MAX: u16 = 16_384;
    let (r, y) = match row {
        0 => (0, 2.0),
        _ if row == ROW_MAX - 3 => (ROW_MAX - 7, 16.0),
        _ if row == ROW_MAX - 2 => (ROW_MAX - 6, 16.0),
        _ if row == ROW_MAX - 1 => (ROW_MAX - 5, 14.0),
        _ => (row - 1, 10.0),
    };
    let (c, x) = if col >= COL_MAX - 3 {
        (col - 3, 49.0)
    } else {
        (col + 1, 15.0)
    };
    (r, c, x, y)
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
            let column = key_str(&key, "notes")?;
            out.extend(build(&value, &column)?);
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
        let what = format!("notes on sheet '{}'", worksheet.name());
        for n in &self.0 {
            let Some(idx) = column_index(headers, &n.column, &what, py)? else {
                continue;
            };
            let (row, col, x, y) = note_origin(header_row, idx as u16);
            crate::charts::check_extent_from(
                &format!("notes['{}']", n.column),
                (row, col),
                (x, y),
                n.width,
                n.height,
            )?;
            worksheet
                .insert_note(header_row, idx as u16, &n.note)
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
                key_str(&key, "note_columns")?,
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
    pub fn resolve(
        &self,
        headers: &[String],
        sheet: &str,
        py: Python,
    ) -> PyResult<Vec<(u16, &str)>> {
        let mut out = Vec::with_capacity(self.0.len());
        let what = format!("note_columns on sheet '{sheet}'");
        for (target, source) in &self.0 {
            if let Some(idx) = column_index(headers, target, &what, py)? {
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

/// [`insert_py`] for a DataFrame's note column, which must be text: a value
/// that is neither text nor missing is refused, as the Arrow path refuses a
/// column that is not text.
pub fn insert_text_py(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Bound<'_, PyAny>,
    source: &str,
) -> PyResult<()> {
    if !value.is_instance_of::<pyo3::types::PyString>()
        && !value.is_none()
        && !value.extract::<f64>().is_ok_and(f64::is_nan)
        && !crate::value_cascade::is_pandas_missing(value)?
    {
        return Err(value_err(format!(
            "note_columns: '{source}' must be a text column, but holds {}; cast it to str first",
            value.repr()?
        )));
    }
    insert_py(worksheet, row, col, value)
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
        || crate::value_cascade::is_pandas_missing(value)?
    {
        return Ok(());
    }
    insert_text(worksheet, row, col, &value.str()?.to_cow()?)
}
