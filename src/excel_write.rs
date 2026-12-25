//! Typed cell writes shared by the Excel paths: headers, numbers, strings, links, booleans and datetimes.

use pyo3::prelude::*;
use pyo3::types::PyDict;
use rust_xlsxwriter::{ExcelDateTime, Format, Worksheet};
use std::borrow::Cow;

use crate::errors::{warn_py, xlsx_err};

/// Write a string cell, with an optional explicit format.
pub fn write_string_opt(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: &str,
    fmt: Option<&Format>,
) -> PyResult<()> {
    if let Some(fmt) = fmt {
        worksheet
            .write_string_with_format(row, col, val, fmt)
            .map_err(xlsx_err)?;
    } else {
        worksheet.write_string(row, col, val).map_err(xlsx_err)?;
    }
    Ok(())
}

/// Write a numeric cell, with an optional explicit format. Unlike [`write_num`]
/// this does NOT guard NaN/Inf — callers use it for integer values (and Arrow
/// integral columns) that can never be NaN/Inf.
pub fn write_number_opt(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: f64,
    fmt: Option<&Format>,
) -> PyResult<()> {
    if let Some(fmt) = fmt {
        worksheet
            .write_number_with_format(row, col, val, fmt)
            .map_err(xlsx_err)?;
    } else {
        worksheet.write_number(row, col, val).map_err(xlsx_err)?;
    }
    Ok(())
}

/// Write a boolean cell, with an optional explicit format.
pub fn write_bool_opt(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: bool,
    fmt: Option<&Format>,
) -> PyResult<()> {
    if let Some(fmt) = fmt {
        worksheet
            .write_boolean_with_format(row, col, val, fmt)
            .map_err(xlsx_err)?;
    } else {
        worksheet.write_boolean(row, col, val).map_err(xlsx_err)?;
    }
    Ok(())
}

/// Write a datetime cell, with an optional explicit format. `None` relies on
/// the column format having been set already.
pub fn write_datetime_opt(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: &ExcelDateTime,
    fmt: Option<&Format>,
) -> PyResult<()> {
    if let Some(fmt) = fmt {
        worksheet
            .write_datetime_with_format(row, col, val, fmt)
            .map_err(xlsx_err)?;
    } else {
        worksheet.write_datetime(row, col, val).map_err(xlsx_err)?;
    }
    Ok(())
}

/// How missing values and the infinities are rendered.
///
/// `None` writes an empty cell, which is what every version before this did,
/// so the default keeps existing files byte-identical. The reason to set one
/// is that a blank and a missing value are indistinguishable once written.
///
/// `na` deliberately covers `None`, an Arrow null *and* a float NaN together,
/// the way `pandas.to_csv(na_rep=...)` does. Keeping them apart would be a
/// trap: pandas turns NaN in a float column into an Arrow null, so a knob that
/// only caught true NaN would do nothing on the most common input of all.
#[derive(Clone, Copy, Default)]
pub struct NumReps<'a> {
    pub na: Option<&'a str>,
    pub inf: Option<&'a str>,
}

impl<'a> NumReps<'a> {
    /// Text for a missing value, or `""` when none was set.
    ///
    /// Takes `self` by value — the struct is `Copy`, and the borrow must be of
    /// the caller's strings rather than of `self`, or a sink holding a
    /// `NumReps` could not pass the text to its own `&mut self` method.
    pub fn na_text(self) -> &'a str {
        self.na.unwrap_or("")
    }

    /// Text for a non-finite `val`, or `None` to leave the cell empty.
    ///
    /// Negative infinity takes `inf` with a `-` in front, matching what
    /// `rust_xlsxwriter` and Excel use themselves ("INF" / "-INF").
    pub fn text_for(self, val: f64) -> Option<Cow<'a, str>> {
        if val.is_nan() {
            self.na.map(Cow::Borrowed)
        } else if val.is_infinite() {
            self.inf.map(|t| {
                if val.is_sign_negative() {
                    Cow::Owned(format!("-{t}"))
                } else {
                    Cow::Borrowed(t)
                }
            })
        } else {
            None
        }
    }
}

/// Write a numeric cell with optional float format. NaN/Inf follow `reps`.
pub fn write_num(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: f64,
    float_fmt: Option<&Format>,
    reps: NumReps<'_>,
) -> PyResult<()> {
    if val.is_nan() || val.is_infinite() {
        // Keep the format on the text so a banded row has no unshaded hole.
        let text = reps.text_for(val).unwrap_or(Cow::Borrowed(""));
        write_string_opt(worksheet, row, col, &text, float_fmt)?;
    } else if let Some(fmt) = float_fmt {
        worksheet
            .write_number_with_format(row, col, val, fmt)
            .map_err(xlsx_err)?;
    } else {
        worksheet.write_number(row, col, val).map_err(xlsx_err)?;
    }
    Ok(())
}

/// Largest integer magnitude an f64 holds for every value up to it. Past it
/// a number cell would change the value, so such integers go in as text.
pub const MAX_EXACT_INT: u64 = 1 << 53;

/// Integers written as text because they are past 2^53, counted per column
/// for one warning each once the sheet is written. A `RefCell` since every
/// write path already carries the layout, but only by shared reference.
#[derive(Default)]
pub struct BigInts(std::cell::RefCell<std::collections::BTreeMap<u16, usize>>);

impl BigInts {
    /// Write an integer, as a number when an f64 holds it exactly and as its
    /// digits otherwise. `int` is the magnitude test, `digits` only runs when
    /// it fails. True when it wrote a number.
    pub fn write(
        &self,
        worksheet: &mut Worksheet,
        row: u32,
        col: u16,
        int: Option<i64>,
        digits: impl FnOnce() -> PyResult<String>,
        fmt: Option<&Format>,
    ) -> PyResult<bool> {
        match int {
            Some(v) if v.unsigned_abs() <= MAX_EXACT_INT => {
                write_number_opt(worksheet, row, col, v as f64, fmt).map(|()| true)
            }
            _ => {
                *self.0.borrow_mut().entry(col).or_default() += 1;
                write_string_opt(worksheet, row, col, &digits()?, fmt).map(|()| false)
            }
        }
    }

    /// A Python int, which can be any size. True when it wrote a number.
    pub fn write_py(
        &self,
        worksheet: &mut Worksheet,
        row: u32,
        col: u16,
        value: &Bound<'_, PyAny>,
        fmt: Option<&Format>,
    ) -> PyResult<bool> {
        let int = value.extract::<i64>().ok();
        // Only a real int is too big; anything else that fails, such as a
        // missing marker, is not one and errors as it used to.
        if int.is_none() && !value.is_instance_of::<pyo3::types::PyInt>() {
            return write_number_opt(worksheet, row, col, value.extract()?, fmt).map(|()| true);
        }
        let digits = || Ok(value.str()?.to_str()?.to_owned());
        self.write(worksheet, row, col, int, digits, fmt)
    }

    pub fn warn(&self, sheet: &str, headers: &[String], py: Python) -> PyResult<()> {
        for (&col, &n) in self.0.borrow().iter() {
            let name = headers.get(col as usize).map_or("?", String::as_str);
            let what = if n == 1 { "integer" } else { "integers" };
            warn_py(
                py,
                &format!(
                    "sheet '{sheet}', column '{name}': {n} {what} beyond 2^53 written as text, since Excel \
                     stores numbers as 64-bit floats and would change their digits"
                ),
            )?;
        }
        Ok(())
    }
}

/// Write a string as a clickable link, falling back to plain text when it is
/// not one.
///
/// `write_url` rejects anything it cannot classify — ordinary text, an empty
/// string, or a URL past Excel's 2083-character limit — so calling it blindly
/// over a column would abort the whole export on the first blank cell. A value
/// that is not a link is therefore written as its literal text: visible and
/// correct, just not clickable.
pub fn write_url_or_text(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    val: &str,
    col_fmt: Option<&Format>,
    plain: Option<&Format>,
    text: Option<&str>,
) -> PyResult<()> {
    // `col_fmt` is the column's own format, which replaces the link style as
    // the crate does for any explicit format. `plain` is what a cell with no
    // format of its own carries on this row (a band, a row format): that goes
    // into the link style rather than replacing it.
    let styled;
    let fmt = match (col_fmt, plain) {
        (None, Some(p)) => {
            styled = Format::new().set_hyperlink().merge(p);
            Some(&styled)
        }
        _ => col_fmt,
    };
    // Display text rides on the Url itself rather than a second write, which
    // would overwrite the format the first one applied.
    let link = match text {
        Some(t) => rust_xlsxwriter::Url::new(val).set_text(t),
        None => rust_xlsxwriter::Url::new(val),
    };
    let wrote = match fmt {
        Some(f) => worksheet.write_url_with_format(row, col, link, f).is_ok(),
        None => worksheet.write_url(row, col, link).is_ok(),
    };
    if wrote {
        return Ok(());
    }
    write_string_opt(worksheet, row, col, val, col_fmt.or(plain))
}

/// One column's link settings.
#[derive(Clone, Copy, Default)]
pub struct UrlCol {
    /// The column was listed in `url_columns`, so its text becomes a link.
    pub link: bool,
    /// Index of the column supplying the display text, when the caller passed
    /// the mapping form. `None` shows the URL itself.
    pub text_col: Option<usize>,
}

/// Resolve `url_columns` against `headers`.
///
/// Two shapes, because showing the URL itself is rarely what a report wants:
/// a list names the link columns, a dict maps each link column to the column
/// holding its display text (`{"url": "product_name"}`).
///
/// Unknown names warn and are skipped, matching `column_formats` — a stray
/// name costs a link, not the export.
pub fn resolve_url_columns(
    url_columns: Option<&Bound<'_, PyAny>>,
    headers: &[String],
    py: Python,
) -> PyResult<Vec<UrlCol>> {
    let mut cols = vec![UrlCol::default(); headers.len()];
    let Some(spec) = url_columns else {
        return Ok(cols);
    };
    let warnings = py.import("warnings")?;
    let warn = |msg: String| -> PyResult<()> {
        warnings.call_method1("warn", (msg,))?;
        Ok(())
    };

    let pairs: Vec<(String, Option<String>)> = if let Ok(map) = spec.cast::<PyDict>() {
        map.iter()
            .map(|(k, v)| Ok((k.extract::<String>()?, Some(v.extract::<String>()?))))
            .collect::<PyResult<_>>()?
    } else {
        spec.extract::<Vec<String>>()?
            .into_iter()
            .map(|name| (name, None))
            .collect()
    };

    for (name, text_name) in pairs {
        let Some(idx) = headers.iter().position(|h| h == &name) else {
            warn(format!("url_columns: unknown column '{name}', skipped"))?;
            continue;
        };
        let text_col = match text_name {
            Some(t) => match headers.iter().position(|h| h == &t) {
                Some(ti) => Some(ti),
                None => {
                    warn(format!(
                        "url_columns: unknown display-text column '{t}' for '{name}', \
                         showing the URL instead"
                    ))?;
                    None
                }
            },
            None => None,
        };
        cols[idx] = UrlCol {
            link: true,
            text_col,
        };
    }
    Ok(cols)
}

/// Write a header cell on `row`, optionally bold, and mark the column
/// as an index (bold) column if listed in `index_columns`.
/// When `header_fmt` is `Some`, it wins over `bold_headers` for the cell itself.
#[allow(clippy::too_many_arguments)]
pub fn write_header(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    header: &str,
    bold_headers: bool,
    bold_fmt: &Format,
    index_columns: Option<&Vec<String>>,
    header_fmt: Option<&Format>,
    row_fmt: Option<&Format>,
) -> PyResult<()> {
    // A cell's own format replaces its row's, so the row's goes into it.
    let with_row = |fmt| with_row_format(fmt, row_fmt);
    if index_columns.is_some_and(|cols| cols.iter().any(|c| c == header)) {
        worksheet
            .set_column_format(col, bold_fmt)
            .map_err(xlsx_err)?;
    }
    if let Some(fmt) = header_fmt {
        worksheet
            .write_string_with_format(row, col, header, &with_row(fmt))
            .map_err(xlsx_err)?;
        return Ok(());
    }
    if bold_headers {
        worksheet
            .write_string_with_format(row, col, header, &with_row(bold_fmt))
            .map_err(xlsx_err)?;
    } else {
        worksheet.write_string(row, col, header).map_err(xlsx_err)?;
    }
    Ok(())
}

/// `fmt` with `row_fmt` merged in, the cell's own properties winning.
pub fn with_row_format<'a>(fmt: &'a Format, row_fmt: Option<&Format>) -> Cow<'a, Format> {
    match row_fmt {
        Some(r) => Cow::Owned(fmt.merge(r)),
        None => Cow::Borrowed(fmt),
    }
}

/// Write every header cell for a sheet on `row` via [`write_header`].
#[allow(clippy::too_many_arguments)]
pub fn write_all_headers(
    worksheet: &mut Worksheet,
    row: u32,
    headers: &[String],
    bold_headers: bool,
    bold_fmt: &Format,
    index_columns: Option<&Vec<String>>,
    header_fmt: Option<&Format>,
    row_fmt: Option<&Format>,
) -> PyResult<()> {
    for (col, header) in headers.iter().enumerate() {
        write_header(
            worksheet,
            row,
            col as u16,
            header,
            bold_headers,
            bold_fmt,
            index_columns,
            header_fmt,
            row_fmt,
        )?;
    }
    Ok(())
}
