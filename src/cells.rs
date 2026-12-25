//! Single cells outside the data block, from a `cells` mapping keyed by A1
//! reference: a title above the header, a note beside a figure, a signature
//! line below the data.
//!
//! Cells on or above the header row go in before it. Any other cell goes in
//! after the data, and takes the sheet out of constant-memory mode, which
//! cannot revisit a flushed row; the data's length is not known in advance,
//! so a cell meant for below it cannot be told from one beside it.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDate, PyDateTime, PyDict, PyInt, PyString, PyTime};
use rust_xlsxwriter::{ExcelDateTime, Format, Formula, Note, Worksheet};

use crate::datetime::{py_date_to_excel, py_datetime_to_excel, py_time_to_excel};
use crate::errors::{warn_py, xlsx_err, LAST_COL, LAST_ROW};
use crate::excel_write::{write_num, write_opt, NumReps, MAX_EXACT_INT};
use crate::options::{extract_as, value_err};

const KEYS: [&str; 4] = ["value", "formula", "format", "note"];

const DATE_FORMAT: &str = "yyyy-mm-dd";
const DATETIME_FORMAT: &str = "yyyy-mm-dd hh:mm:ss";

pub enum Value {
    Text(String),
    Number(f64),
    Bool(bool),
    /// With the number format it shows in unless the cell has its own:
    /// a date, a datetime or a time of day.
    DateTime(ExcelDateTime, &'static str),
    Formula(String),
    Rich(Py<crate::rich_text::RichText>),
    Blank,
}

struct Cell {
    row: u32,
    col: u16,
    value: Value,
    format: Option<Format>,
    note: Option<String>,
}

#[derive(Default)]
pub struct Cells(Vec<Cell>);

/// `"B3"` as `(row, col)`, both 0-based.
fn parse_ref(reference: &str) -> Option<(u32, u16)> {
    let split = reference.find(|c: char| c.is_ascii_digit())?;
    let (letters, digits) = reference.split_at(split);
    if letters.is_empty() || letters.len() > 3 || !letters.chars().all(|c| c.is_ascii_uppercase()) {
        return None;
    }
    let col = letters
        .bytes()
        .fold(0u32, |n, b| n * 26 + u32::from(b - b'A' + 1))
        - 1;
    let row: u32 = digits.parse().ok()?;
    ((1..=LAST_ROW + 1).contains(&row) && col as usize <= LAST_COL).then(|| (row - 1, col as u16))
}

/// The value, or `None` for a type no cell takes as itself.
fn known(v: &Bound<'_, PyAny>, at: &str) -> PyResult<Option<Value>> {
    // `pd.NaT` is a datetime whose fields are NaN, so it is caught here.
    if v.is_none() || crate::value_cascade::is_pandas_missing(v)? {
        return Ok(Some(Value::Blank));
    }
    if let Ok(s) = v.cast::<PyString>() {
        let s = s.to_str()?;
        crate::errors::check_text(s, at)?;
        return Ok(Some(Value::Text(s.to_owned())));
    }
    // numpy's bool too, which would otherwise pass as a number.
    if let Ok(b) = v.extract::<bool>() {
        return Ok(Some(Value::Bool(b)));
    }
    let out_of_range = || {
        let text = match v.cast::<PyDate>() {
            Ok(_) => crate::datetime::iso_text(v),
            Err(_) => v.to_string(),
        };
        crate::datetime::calendar_err_at(at, &text)
    };
    if let Ok(dt) = v.cast::<PyDateTime>() {
        let dt = py_datetime_to_excel(dt)?.ok_or_else(out_of_range)?;
        return Ok(Some(Value::DateTime(dt, DATETIME_FORMAT)));
    }
    if let Ok(d) = v.cast::<PyDate>() {
        let d = py_date_to_excel(d)?.ok_or_else(out_of_range)?;
        return Ok(Some(Value::DateTime(d, DATE_FORMAT)));
    }
    if let Ok(t) = v.cast::<PyTime>() {
        return Ok(Some(Value::DateTime(
            py_time_to_excel(t)?,
            crate::format::TIME_FORMAT,
        )));
    }
    // As the data writes it: microseconds is all a `datetime` holds.
    if v.get_type().name()?.to_cow()? == "datetime64" {
        let item = crate::value_cascade::datetime64_item(v)?.ok_or_else(out_of_range)?;
        if item.is_none() {
            return Ok(Some(Value::Blank));
        }
        let dt = item.cast::<PyDateTime>().map_err(|_| out_of_range())?;
        let dt = py_datetime_to_excel(dt)?.ok_or_else(out_of_range)?;
        return Ok(Some(Value::DateTime(dt, DATETIME_FORMAT)));
    }
    if let Ok(r) = v.cast::<crate::rich_text::RichText>() {
        crate::errors::check_text(&r.get().plain(), at)?;
        return Ok(Some(Value::Rich(r.clone().unbind())));
    }
    // A numpy duration passes `__index__` and a complex `float()`, which
    // would write a count or drop the imaginary part; the data refuses both.
    if matches!(crate::value_cascade::numpy_kind(v), Some('c' | 'm')) {
        return Ok(None);
    }
    // Past 2^53 a float would change the digits, so it goes in as text, as
    // in the data. A numpy integer comes in through `__index__`.
    let int = v.cast::<PyInt>().ok().cloned().or_else(|| {
        (unsafe { pyo3::ffi::PyIndex_Check(v.as_ptr()) } != 0)
            .then(|| v.call_method0("__index__").ok()?.cast_into::<PyInt>().ok())
            .flatten()
    });
    if let Some(i) = int {
        if let Some(n) = i
            .extract::<i64>()
            .ok()
            .filter(|n| n.unsigned_abs() <= MAX_EXACT_INT)
        {
            return Ok(Some(Value::Number(n as f64)));
        }
        warn_py(
            v.py(),
            &format!(
                "{at} is an integer beyond 2^53, written as text, since Excel \
                 stores numbers as 64-bit floats and would change its digits"
            ),
        )?;
        return Ok(Some(Value::Text(i.str()?.to_str()?.to_owned())));
    }
    if let Ok(n) = v.extract::<f64>() {
        // A numpy float32/float16 keeps its short decimal, as in the data.
        let n = crate::csv_text::shortest(n, crate::csv_text::numpy_float_width(v));
        return Ok(Some(Value::Number(n)));
    }
    Ok(None)
}

pub fn value(v: &Bound<'_, PyAny>, at: &str) -> PyResult<Value> {
    known(v, at)?.ok_or_else(|| {
        let name = v
            .get_type()
            .name()
            .map(|n| n.to_string())
            .unwrap_or_default();
        value_err(format!(
            "{at} takes text, RichText, a number, a bool, a date, a time or None, not {name}"
        ))
    })
}

/// [`value`], but any other type is written as its text, as a merge's value
/// always was.
pub fn value_or_text(v: &Bound<'_, PyAny>, at: &str) -> PyResult<Value> {
    match known(v, at)? {
        Some(value) => Ok(value),
        None => {
            let text = v.str()?.to_str()?.to_owned();
            crate::errors::check_text(&text, at)?;
            Ok(Value::Text(text))
        }
    }
}

impl Cells {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let Some(spec) = spec else {
            return Ok(Cells::default());
        };
        let map = spec
            .cast::<PyDict>()
            .map_err(|_| value_err("cells must be a dict keyed by A1 reference".into()))?;
        let mut out = Vec::with_capacity(map.len());
        for (key, item) in map.iter() {
            let at: String = key
                .extract()
                .map_err(|_| value_err("cells keys must be A1 references like 'B3'".into()))?;
            let (row, col) = parse_ref(&at).ok_or_else(|| {
                value_err(format!("cells: '{at}' is not an A1 reference like 'B3'"))
            })?;
            let Ok(opts) = item.cast::<PyDict>() else {
                out.push(Cell {
                    row,
                    col,
                    value: value(&item, &format!("cells: '{at}'"))?,
                    format: None,
                    note: None,
                });
                continue;
            };
            for k in opts.keys().iter() {
                let name: String = k.extract()?;
                if !KEYS.contains(&name.as_str()) {
                    return Err(value_err(format!(
                        "cells: unknown key '{name}' for '{at}' (expected one of {})",
                        KEYS.join(", ")
                    )));
                }
            }
            let what = format!("cells: '{at}'");
            let given = opts.get_item("value")?;
            let formula = opts.get_item("formula")?;
            let value = match (given, formula) {
                (Some(_), Some(_)) => {
                    return Err(value_err(format!(
                        "cells: '{at}' takes 'value' or 'formula', not both"
                    )))
                }
                (_, Some(f)) => {
                    let f: String = extract_as(&f, "formula", &what)?;
                    crate::formula::check_formula(&f, &what)?;
                    if let Some(token) = crate::formula::unknown_placeholder(&f, &[]) {
                        return Err(value_err(format!(
                            "{what}: '{token}' would be written as it is; placeholders such \
                             as {{row}} are filled only in formula_columns, totals_row, \
                             conditional_formats and data_validations. Formula: {f}"
                        )));
                    }
                    Value::Formula(f)
                }
                (Some(v), None) => value(&v, &what)?,
                (None, None) => Value::Blank,
            };
            let format = match opts.get_item("format")? {
                Some(f) => Some(extract_as::<crate::format::Format>(&f, "format", &what)?.inner),
                None => None,
            };
            let note = match opts.get_item("note")? {
                Some(n) => {
                    let note: String = extract_as(&n, "note", &what)?;
                    crate::notes::has_text(&note, &format!("{what}: note"))?;
                    Some(note)
                }
                None => None,
            };
            out.push(Cell {
                row,
                col,
                value,
                format,
                note,
            });
        }
        // Constant-memory mode writes rows in order.
        out.sort_by_key(|c| (c.row, c.col));
        Ok(Cells(out))
    }

    /// True when a cell sits below the header row, which constant-memory
    /// mode could only reach after it had flushed that row.
    pub fn needs_buffered_rows(&self, header_row: u32) -> bool {
        self.0.iter().any(|c| c.row > header_row)
    }

    /// Refuse a cell on the header or the data, from `header_row` to
    /// `last_row`: the header would overwrite it, and it would overwrite the
    /// data, either way without a word.
    pub fn check_block(&self, header_row: u32, last_row: u32, headers: &[String]) -> PyResult<()> {
        let clash = self.0.iter().find(|c| {
            (header_row..=last_row).contains(&c.row) && usize::from(c.col) < headers.len()
        });
        let Some(c) = clash else { return Ok(()) };
        let at = rust_xlsxwriter::utility::row_col_to_cell(c.row, c.col);
        let column = &headers[usize::from(c.col)];
        Err(value_err(if c.row == header_row {
            format!(
                "cells: '{at}' is the header cell of column '{column}'; use header_row to \
                 make room, or put the cell beside the header"
            )
        } else {
            format!(
                "cells: '{at}' is inside the data, in column '{column}'; put the cell beside \
                 or below it"
            )
        }))
    }

    /// The cells in `rows`.
    pub fn apply(
        &self,
        worksheet: &mut Worksheet,
        rows: std::ops::Range<u32>,
        reps: NumReps<'_>,
        row_formats: &[(u32, Format)],
    ) -> PyResult<()> {
        for c in self.0.iter().filter(|c| rows.contains(&c.row)) {
            let (row, col) = (c.row, c.col);
            let row_fmt = row_formats.iter().find(|(r, _)| *r == row).map(|(_, f)| f);
            write(
                worksheet,
                row,
                col,
                &c.value,
                c.format.as_ref(),
                row_fmt,
                reps,
            )?;
            if let Some(text) = &c.note {
                worksheet
                    .insert_note(row, col, &Note::new(text).add_author_prefix(false))
                    .map_err(xlsx_err)?;
            }
        }
        Ok(())
    }

    /// Rewrite each cell with no format with `guard`'s format for its
    /// column, under its row's format; see [`crate::worksheet::DateGuard`].
    pub fn keep_general<'f>(
        &self,
        worksheet: &mut Worksheet,
        guard: impl Fn(usize) -> Option<&'f Format>,
        layout: &crate::layout::SheetLayout,
    ) -> PyResult<()> {
        for c in self.0.iter().filter(|c| c.format.is_none()) {
            if let Some(g) = guard(usize::from(c.col)) {
                let row_fmt = layout.row_format(c.row);
                keep_general(worksheet, c.row, c.col, &c.value, g, row_fmt, layout.reps())?;
            }
        }
        Ok(())
    }

    /// Refuse a cell inside a merged range, the top-left one included: the
    /// merge covers it, so it would be written where nobody can see it.
    pub fn check_merges(&self, merges: &[(u32, u16, u32, u16)]) -> PyResult<()> {
        for c in &self.0 {
            let hit = merges.iter().find(|(r1, c1, r2, c2)| {
                (*r1..=*r2).contains(&c.row) && (*c1..=*c2).contains(&c.col)
            });
            if let Some((r1, c1, r2, c2)) = hit {
                let at = rust_xlsxwriter::utility::row_col_to_cell(c.row, c.col);
                let range = rust_xlsxwriter::utility::cell_range(*r1, *c1, *r2, *c2);
                return Err(value_err(format!(
                    "cells: '{at}' is inside the merged range {range}, which would hide it; \
                     give the merge that value, or move the cell"
                )));
            }
        }
        Ok(())
    }
}

/// Write `value` again with `general`, unless it carries a format anyway (a
/// datetime) or is no cell at all (a blank). On a `row_formats` row the
/// row's format goes on top: a cell without one would combine it with the
/// column's datetime format. A number format of the row's wins over General.
pub fn keep_general(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Value,
    general: &Format,
    row_fmt: Option<&Format>,
    reps: NumReps<'_>,
) -> PyResult<()> {
    if matches!(value, Value::DateTime(..) | Value::Blank) {
        return Ok(());
    }
    let merged = row_fmt.map(|r| r.merge(general));
    write(
        worksheet,
        row,
        col,
        value,
        Some(merged.as_ref().unwrap_or(general)),
        None,
        reps,
    )
}

/// Write one value, as a cell in `cells` or the value of a merged range.
/// `row_fmt` is the row's `row_formats` entry: a cell's own format replaces
/// the row's, so the row's is merged into it, the cell's properties winning.
pub fn write(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: &Value,
    fmt: Option<&Format>,
    row_fmt: Option<&Format>,
    reps: NumReps<'_>,
) -> PyResult<()> {
    let merged;
    let fmt = match (fmt, row_fmt) {
        (Some(f), Some(r)) => {
            merged = f.merge(r);
            Some(&merged)
        }
        _ => fmt,
    };
    match value {
        Value::Text(s) => write_opt(worksheet, row, col, s, fmt),
        // NaN and infinity as in the data: blank, or `na_rep` and
        // `inf_value`.
        Value::Number(n) => write_num(worksheet, row, col, *n, fmt, reps),
        Value::Bool(b) => write_opt(worksheet, row, col, *b, fmt),
        Value::DateTime(dt, num_format) => {
            let default = Format::new().set_num_format(*num_format);
            // A given format without a number format, say only alignment,
            // keeps the date one rather than showing the serial number.
            let fmt = match (fmt, row_fmt) {
                (Some(f), _) => f.merge(&default),
                (None, Some(r)) => default.merge(r),
                (None, None) => default,
            };
            write_opt(worksheet, row, col, dt, Some(&fmt))
        }
        Value::Formula(f) => write_opt(worksheet, row, col, Formula::new(f), fmt),
        Value::Rich(r) => r.get().write(worksheet, row, col, fmt),
        Value::Blank => match fmt {
            Some(f) => worksheet
                .write_blank(row, col, f)
                .map(|_| ())
                .map_err(xlsx_err),
            None => Ok(()),
        },
    }
}

#[cfg(test)]
mod tests {
    use super::parse_ref;

    #[test]
    fn a1_references() {
        assert_eq!(parse_ref("A1"), Some((0, 0)));
        assert_eq!(parse_ref("AB12"), Some((11, 27)));
        assert_eq!(parse_ref("XFD1048576"), Some((1_048_575, 16_383)));
        for bad in ["", "A", "1", "a1", "A0", "XFE1", "A1048577", "A1B"] {
            assert_eq!(parse_ref(bad), None, "{bad}");
        }
    }
}
