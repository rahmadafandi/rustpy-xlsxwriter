//! Outline grouping — the collapsible +/- brackets beside rows and columns.
//!
//! Applied at two different points, which the split methods below reflect.
//! Row groups set row options, so they go in before the first data row like
//! the heights do: constant-memory mode cannot revisit a flushed row. Column
//! groups are named by header, and the headers are only known once the first
//! record has been read, so those go in after the data with the other
//! column-keyed options.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{Worksheet, XlsxError};

use crate::options::{extract_as, value_err};
use crate::worksheet::xlsx_err;

const KEYS: [&str; 4] = ["rows", "columns", "symbols_above", "symbols_to_left"];

/// The crate's default column width in pixels, for the default format this
/// crate always uses.
const DEFAULT_COL_WIDTH: u32 = 64;

#[derive(Default)]
pub struct Outline {
    /// `(first_row, last_row, collapsed)`, by sheet row index.
    rows: Vec<(u32, u32, bool)>,
    /// `(first_header, last_header, collapsed)`, by column name.
    columns: Vec<(String, String, bool)>,
    symbols_above: Option<bool>,
    symbols_to_left: Option<bool>,
}

/// One group entry: `{"from": ..., "to": ..., "collapsed": bool}`.
///
/// The bounds come back unextracted — rows are indices and columns are header
/// names, so each caller narrows them itself. A generic here would need its
/// extraction error to convert to `PyErr`, which is more bound than the two
/// call sites are worth.
fn group_parts<'py>(
    item: &Bound<'py, PyAny>,
    what: &str,
) -> PyResult<(Bound<'py, PyAny>, Bound<'py, PyAny>, bool)> {
    let map = item.cast::<PyDict>().map_err(|_| {
        value_err(format!(
            "outline: every '{what}' group must be a dict with 'from' and 'to'"
        ))
    })?;
    for key in map.keys().iter() {
        let name = crate::options::key_str(&key, "outline")?;
        if !["from", "to", "collapsed"].contains(&name.as_str()) {
            return Err(value_err(format!(
                "outline: unknown key '{name}' in a '{what}' group \
                 (expected from, to, collapsed)"
            )));
        }
    }
    let first = map
        .get_item("from")?
        .ok_or_else(|| value_err(format!("outline: a '{what}' group needs 'from'")))?;
    let last = map
        .get_item("to")?
        .ok_or_else(|| value_err(format!("outline: a '{what}' group needs 'to'")))?;
    let collapsed = match map.get_item("collapsed")? {
        Some(v) => extract_as(&v, "collapsed", "outline")?,
        None => false,
    };
    Ok((first, last, collapsed))
}

/// The list of groups under `rows` or `columns`.
fn groups<'py>(
    value: &Bound<'py, PyAny>,
    what: &str,
) -> PyResult<Bound<'py, pyo3::types::PyIterator>> {
    let err = || value_err(format!("outline: '{what}' must be a list of groups"));
    // A dict iterates its keys, so a single group would read as a list of
    // its key names.
    if value.is_instance_of::<PyDict>() {
        return Err(err());
    }
    value.try_iter().map_err(|_| err())
}

/// The crate's refusal of a group, as a `ValueError` naming the option.
fn group_err(e: XlsxError) -> PyErr {
    match e {
        XlsxError::MaxGroupLevelExceeded => {
            value_err("outline: groups nest more than 7 deep, Excel's limit".to_string())
        }
        XlsxError::RowColumnLimitError => value_err(
            "outline: a group reaches past Excel's last row or column, or a collapsed \
                 group ends on it, leaving no row or column after it for the collapse marker"
                .to_string(),
        ),
        e => xlsx_err(e),
    }
}

impl Outline {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut outline = Outline::default();
        let Some(spec) = spec else {
            return Ok(outline);
        };
        let map = spec
            .cast::<PyDict>()
            .map_err(|_| value_err("outline must be a dict".to_string()))?;

        for (key, value) in map.iter() {
            let name = crate::options::key_str(&key, "outline")?;
            match name.as_str() {
                "rows" => {
                    for item in groups(&value, "rows")? {
                        let (first, last, collapsed) = group_parts(&item?, "rows")?;
                        outline.rows.push((
                            extract_as(&first, "from", "outline")?,
                            extract_as(&last, "to", "outline")?,
                            collapsed,
                        ));
                    }
                }
                "columns" => {
                    for item in groups(&value, "columns")? {
                        let (first, last, collapsed) = group_parts(&item?, "columns")?;
                        outline.columns.push((
                            extract_as(&first, "from", "outline")?,
                            extract_as(&last, "to", "outline")?,
                            collapsed,
                        ));
                    }
                }
                "symbols_above" => {
                    outline.symbols_above = Some(extract_as(&value, &name, "outline")?)
                }
                "symbols_to_left" => {
                    outline.symbols_to_left = Some(extract_as(&value, &name, "outline")?)
                }
                _ => {
                    return Err(value_err(format!(
                        "outline: unknown key '{name}' (expected one of {})",
                        KEYS.join(", ")
                    )))
                }
            }
        }

        for (first, last, _) in &outline.rows {
            if first > last {
                return Err(value_err(format!(
                    "outline: row group 'from' ({first}) is after 'to' ({last})"
                )));
            }
        }
        Ok(outline)
    }

    /// True when a collapsed group hides this sheet row.
    pub fn hides_row(&self, row: u32) -> bool {
        self.rows
            .iter()
            .any(|&(first, last, collapsed)| collapsed && (first..=last).contains(&row))
    }

    /// True when a collapsed group hides this column.
    pub fn hides_column(&self, col: usize, headers: &[String]) -> bool {
        let at = |name: &String| headers.iter().position(|h| h == name);
        self.columns.iter().any(|(from, to, collapsed)| {
            *collapsed && matches!((at(from), at(to)), (Some(f), Some(l)) if (f..=l).contains(&col))
        })
    }

    /// Row groups and the symbol positions, before the first data row.
    pub fn apply_rows(&self, worksheet: &mut Worksheet) -> PyResult<()> {
        if let Some(on) = self.symbols_above {
            worksheet.group_symbols_above(on);
        }
        if let Some(on) = self.symbols_to_left {
            worksheet.group_symbols_to_left(on);
        }
        // The crate raises the sheet's outline level, which Excel sizes the
        // +/- gutter from, only for a row that already has options; hiding
        // then unhiding the row creates that entry, or leaves a row format's
        // as it was. Nothing hides a row before this: heights, a height of 0
        // included, come after; see `SheetLayout::apply`.
        for row in self.rows.iter().flat_map(|(first, last, _)| *first..=*last) {
            worksheet
                .set_row_hidden(row)
                .and_then(|w| w.set_row_unhidden(row))
                .map_err(group_err)?;
        }
        for (first, last, collapsed) in &self.rows {
            if *collapsed {
                worksheet.group_rows_collapsed(*first, *last)
            } else {
                worksheet.group_rows(*first, *last)
            }
            .map_err(group_err)?;
        }
        Ok(())
    }

    /// Column groups, once the headers that name them are known.
    ///
    /// An unknown name warns and is skipped, like the other column-keyed
    /// options — a missing bracket is not worth failing an export over.
    pub fn apply_columns(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        autofit: bool,
        py: Python,
    ) -> PyResult<()> {
        if self.columns.is_empty() {
            return Ok(());
        }
        let warnings = py.import("warnings")?;
        for (from, to, collapsed) in &self.columns {
            let (Some(first), Some(last)) = (
                headers.iter().position(|h| h == from),
                headers.iter().position(|h| h == to),
            ) else {
                warnings.call_method1(
                    "warn",
                    (format!(
                        "outline: unknown column in group '{from}'..'{to}', skipped"
                    ),),
                )?;
                continue;
            };
            if first > last {
                return Err(value_err(format!(
                    "outline: column group '{from}' comes after '{to}' in the data"
                )));
            }
            // As for rows: a column needs options for the sheet's level to
            // be raised. The default width the crate's own entry would have
            // keeps the column as it was; widths are set after this. Under
            // autofit it goes in as an autofit width, which `autofit()` then
            // replaces; a user width it would only ever widen.
            for col in first as u16..=last as u16 {
                if autofit {
                    worksheet.set_column_autofit_width(col, DEFAULT_COL_WIDTH)
                } else {
                    worksheet.set_column_width_pixels(col, DEFAULT_COL_WIDTH)
                }
                .map_err(group_err)?;
            }
            // A collapsed group marks the column after it with the crate's
            // own fixed-width entry, which autofit would only widen.
            if *collapsed && autofit && last + 1 < headers.len() {
                worksheet
                    .set_column_autofit_width(last as u16 + 1, DEFAULT_COL_WIDTH)
                    .map_err(group_err)?;
            }
            if *collapsed {
                worksheet.group_columns_collapsed(first as u16, last as u16)
            } else {
                worksheet.group_columns(first as u16, last as u16)
            }
            .map_err(group_err)?;
        }
        Ok(())
    }
}
