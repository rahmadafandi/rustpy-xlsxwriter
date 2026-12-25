//! Per-sheet settings, resolved once and applied around the data.
//!
//! [`SheetLayout`] is the bag every write path carries: what the caller asked
//! for, already parsed and validated, so the row loops never touch a Python
//! object. Its parts land at two different moments — merges, heights, page
//! setup and images before the first data row, because constant-memory mode
//! cannot revisit a flushed one; the autofilter and totals row after it,
//! because their ranges depend on how many rows there turned out to be.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{Format, Worksheet};

use crate::errors::{xlsx_err, LAST_COL, LAST_ROW};
use crate::excel_write::NumReps;
use crate::formula::{excel_function, TotalsCell};
use crate::options::value_err;

/// Row-level layout for one sheet, resolved from Python before any cell is
/// written.
///
/// Constant-memory mode flushes each row as soon as the next one starts and
/// cannot revisit it — a `merge_range` or `set_row_height` aimed at a row that
/// has already gone out is *silently* dropped (`rust_xlsxwriter` prints to
/// stderr and carries on). So every one of these is applied up front, in
/// [`SheetLayout::apply`], before the first data cell.
#[derive(Default)]
pub struct SheetLayout {
    /// Row index the header is written on. Data starts at `header_row + 1`.
    pub header_row: u32,
    /// `(first_row, first_col, last_row, last_col, value, format)`.
    pub merges: Vec<(u32, u16, u32, u16, crate::cells::Value, Option<Format>)>,
    pub row_heights: Vec<(u32, f64)>,
    pub row_formats: Vec<(u32, Format)>,
    /// Background colour for alternating data rows, as given by the caller.
    pub band_color: Option<String>,
    /// Add a filter dropdown over the header row and its data. Unlike the rest
    /// of this struct this is applied *after* the data, in
    /// [`SheetLayout::apply_autofilter`] — the range needs the final row count,
    /// which is only known once the last row has been written.
    pub autofilter: bool,
    /// Filter conditions by column name; see [`crate::filter`]. Applied with
    /// the autofilter, and they need the sheet buffered.
    pub filters: Vec<crate::filter::Filter>,
    /// Columns a filter condition cannot be applied to; filled as the data is
    /// written and checked in [`SheetLayout::apply_autofilter`].
    pub unfilterable: crate::filter::Unfilterable,
    /// `(column name, aggregate or raw formula)` for the totals row. Applied
    /// after the data: the row sits below it and the ranges depend on how many
    /// rows there turned out to be.
    pub totals: Vec<(String, TotalsCell)>,
    pub totals_label: Option<String>,
    pub totals_format: Option<Format>,
    /// Text for missing values and the infinities. Not geometry like the rest of this
    /// struct, but it is resolved per sheet and every write path already
    /// carries the layout, which beats a parameter on four more functions.
    pub na_text: Option<String>,
    pub inf_text: Option<String>,
    /// Page and print setup; see [`crate::page_setup`].
    pub page: crate::page_setup::PageSetup,
    /// Screen presentation; see [`crate::sheet_view`].
    pub view: crate::sheet_view::SheetView,
    /// Per-column conditional formats. Applied after the data, like the
    /// autofilter, since the range depends on the final row count.
    pub conditional: crate::conditional_format::ConditionalFormats,
    /// Error indicators to suppress; see [`crate::ignore_errors`].
    pub ignore: crate::ignore_errors::IgnoreErrors,
    /// Per-column data validation; see [`crate::data_validation`].
    pub validations: crate::data_validation::DataValidations,
    /// Collapsible row/column groups; see [`crate::outline`].
    pub outline: crate::outline::Outline,
    /// Notes on header cells; see [`crate::notes`].
    pub notes: crate::notes::Notes,
    /// Per-row notes read from other columns; see [`crate::notes::NoteColumns`].
    pub note_columns: crate::notes::NoteColumns,
    /// Single cells outside the data; see [`crate::cells`].
    pub cells: crate::cells::Cells,
    /// Images anchored to cells; see [`crate::images`].
    pub images: crate::images::Images,
    /// Textboxes above the grid; see [`crate::textboxes`].
    pub textboxes: crate::textboxes::Textboxes,
    /// Macro buttons; see [`crate::buttons`].
    pub buttons: crate::buttons::Buttons,
    /// Per-row trend charts; see [`crate::sparklines`].
    pub sparklines: crate::sparklines::Sparklines,
    /// Charts anchored to a cell; see [`crate::charts`].
    pub charts: crate::charts::Charts,
    /// An Excel table over the header and data; see [`crate::table`]. Applied
    /// after the data, since its range depends on the final row count.
    pub table: Option<rust_xlsxwriter::Table>,
    /// Integers past 2^53 written as text; see [`crate::excel_write::BigInts`].
    pub big_ints: crate::excel_write::BigInts,
}

impl SheetLayout {
    /// Borrow the non-finite representations for the write paths.
    pub fn reps(&self) -> NumReps<'_> {
        NumReps {
            na: self.na_text.as_deref(),
            inf: self.inf_text.as_deref(),
        }
    }
}

impl SheetLayout {
    /// The `row_formats` entry for `row`.
    pub fn row_format(&self, row: u32) -> Option<&Format> {
        self.row_formats
            .iter()
            .find(|(r, _)| *r == row)
            .map(|(_, f)| f)
    }

    /// First data row.
    pub fn first_data_row(&self) -> u32 {
        self.header_row + 1
    }

    /// True when `row` (an absolute sheet row) is a shaded band row. The first
    /// data row is left unshaded so banding starts on the second one.
    pub fn is_banded(&self, row: u32) -> bool {
        self.band_color.is_some() && (row - self.first_data_row()) % 2 == 1
    }

    /// Emit merges, row heights and row formats. Must run before data rows.
    pub fn apply(&self, worksheet: &mut Worksheet) -> PyResult<()> {
        self.page.apply(worksheet)?;
        self.view.apply(worksheet);
        self.textboxes.apply(worksheet)?;
        self.buttons.apply(worksheet)?;
        // Row options before any row is written: constant-memory mode
        // reads them when it flushes a row, which writing a later one does.
        // Formats first: `set_row_format` stores the format a cell merges
        // with its column's (a date's number format) only when it creates
        // the row's entry. Heights last, so a height of 0 hides the row even
        // inside a group, whose setup unhides it.
        for (row, fmt) in &self.row_formats {
            worksheet.set_row_format(*row, fmt).map_err(xlsx_err)?;
        }
        self.outline.apply_rows(worksheet)?;
        for (row, height) in &self.row_heights {
            worksheet.set_row_height(*row, *height).map_err(xlsx_err)?;
        }
        // Merges and the cells above the data both write rows, which
        // constant-memory mode takes only in order, so they go in by row.
        let mut merges: Vec<_> = self.merges.iter().collect();
        merges.sort_by_key(|m| m.0);
        let mut done = 0;
        for (r1, c1, r2, c2, value, fmt) in merges {
            self.cells
                .apply(worksheet, done..*r1, self.reps(), &self.row_formats)?;
            done = done.max(*r1);
            let blank = Format::new();
            let given = fmt.as_ref();
            let row_fmt = self.row_format(*r1);
            // A merge's own format replaces its row's, so the row's goes in.
            let fmt = crate::excel_write::with_row_format(given.unwrap_or(&blank), row_fmt);
            // The crate merges only with a string; any other value replaces
            // it in the first cell, which its row still being open allows in
            // constant-memory mode too.
            let text = match value {
                crate::cells::Value::Text(s) => s.as_str(),
                _ => "",
            };
            worksheet
                .merge_range(*r1, *c1, *r2, *c2, text, &fmt)
                .map_err(xlsx_err)?;
            if !matches!(
                value,
                crate::cells::Value::Text(_) | crate::cells::Value::Blank
            ) {
                crate::cells::write(worksheet, *r1, *c1, value, given, row_fmt, self.reps())?;
            }
        }
        self.cells.apply(
            worksheet,
            done..self.first_data_row(),
            self.reps(),
            &self.row_formats,
        )?;
        Ok(())
    }

    /// Refuse a filter condition on a formula column. The crate hides the
    /// rows that do not match by reading each cell's cached result, and a
    /// formula's is blank until Excel recalculates, so every row would hide.
    pub fn check_filters(&self, formula_cols: &[crate::formula::FormulaColumn]) -> PyResult<()> {
        for crate::filter::Filter { column, .. } in &self.filters {
            if formula_cols.iter().any(|fc| &fc.header == column) {
                return Err(value_err(format!(
                    "autofilter: '{column}' is a formula column, whose value is not known until \
                     Excel calculates it, so a condition on it would hide every row; filter on \
                     a data column, or use autofilter=True"
                )));
            }
        }
        Ok(())
    }

    /// Add the filter over `header_row..=header_row + data_rows`. Safe to call
    /// after every row is flushed: the `autoFilter` element lives in the
    /// worksheet footer, not in the row data.
    pub fn apply_autofilter(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        data_rows: u32,
        py: Python,
    ) -> PyResult<()> {
        if !self.autofilter || headers.is_empty() {
            return Ok(());
        }
        worksheet
            .autofilter(
                self.header_row,
                0,
                self.header_row + data_rows,
                (headers.len() - 1) as u16,
            )
            .map_err(xlsx_err)?;
        for crate::filter::Filter {
            column,
            condition,
            blanks,
            text,
            reps,
            shows_blanks,
        } in &self.filters
        {
            let what = format!("autofilter on sheet '{}'", worksheet.name());
            let Some(col) = crate::options::column_index(headers, column, &what, py)? else {
                continue;
            };
            let numbers = self.unfilterable.has_numbers(col);
            if !blanks && self.unfilterable.has(col) {
                // Non-blanks is a text condition, which the next check
                // refuses on a column that also holds numbers.
                let non_blanks = if numbers {
                    ""
                } else {
                    " or non-blanks ({\"criteria\": \"!=\", \"value\": \" \"})"
                };
                return Err(value_err(format!(
                    "autofilter: '{column}' holds dates, times or booleans, and a condition \
                     cannot match date/bool cells, so it would hide those rows; filter on a \
                     number or text column, pick only blanks (None){non_blanks}, or use \
                     autofilter=True"
                )));
            }
            if *text && numbers {
                let reps = if *reps {
                    " (a missing value or an infinity in it stands for the na_rep or inf_value \
                     text those cells are written as)"
                } else {
                    ""
                };
                return Err(value_err(format!(
                    "autofilter: '{column}' holds numbers, and the condition compares with \
                     text{reps}, which cannot match a number cell, so it would hide those rows; \
                     compare with a number (not a numeric string) by ==, !=, <, <=, > or >=, \
                     pick blanks with a list \
                     holding None, or use autofilter=True"
                )));
            }
            if *shows_blanks && self.unfilterable.has_blanks(col) {
                return Err(value_err(format!(
                    "autofilter: '{column}' has blank cells, which Excel shows under this \
                     condition, but the file would open with their rows hidden: rows are \
                     hidden when the file is written, and that never matches a blank cell \
                     against a condition. Give the blanks a value (na_rep sets one for \
                     missing values), list the values to show instead, or use autofilter=True"
                )));
            }
            worksheet
                .filter_column(col as u16, condition)
                .map_err(xlsx_err)?;
        }
        Ok(())
    }

    /// True when this sheet cannot be written in constant-memory mode, which
    /// cannot revisit a flushed row: a table and filter criteria need rows
    /// already written, and so does a cell below the header row. See
    /// [`crate::table`], [`crate::filter`] and [`crate::cells`].
    pub fn needs_buffered_rows(&self) -> bool {
        self.table.is_some()
            || !self.filters.is_empty()
            || self.cells.needs_buffered_rows(self.header_row)
    }

    /// Data rows the sheet's ranges cover. A table needs at least one, so an
    /// empty one gets a blank row, as Excel gives it.
    fn body_rows(&self, data_rows: u32) -> u32 {
        if self.table.is_some() {
            data_rows.max(1)
        } else {
            data_rows
        }
    }

    /// The last row the data block takes, its totals row included. The
    /// header row when there is no data.
    pub fn last_block_row(&self, data_rows: u32) -> u32 {
        let body = self.body_rows(data_rows);
        self.header_row + body + u32::from(self.has_totals() && body > 0)
    }

    fn has_totals(&self) -> bool {
        !self.totals.is_empty() || self.totals_label.is_some()
    }

    /// The formula one totals cell holds. In a table an aggregate becomes the
    /// `SUBTOTAL` Excel's own table totals row uses, which skips filtered rows,
    /// and so it does under an autofilter.
    fn total_formula(&self, cell: &TotalsCell, col: u16, name: &str, data_rows: u32) -> String {
        // A1 notation is 1-based, and the data starts one row below the header.
        let first = self.first_data_row() + 1;
        let last = self.first_data_row() + self.body_rows(data_rows);
        let letter = rust_xlsxwriter::utility::column_number_to_name(col);
        match cell {
            TotalsCell::Aggregate(f) if self.table.is_some() => format!(
                "=SUBTOTAL({},[{}])",
                crate::table::subtotal_code(f),
                crate::table::structured_name(name)
            ),
            TotalsCell::Aggregate(f) if self.autofilter => format!(
                "=SUBTOTAL({},{letter}{first}:{letter}{last})",
                crate::table::subtotal_code(f)
            ),
            TotalsCell::Aggregate(f) => format!("={f}({letter}{first}:{letter}{last})"),
            TotalsCell::Formula(t) => crate::formula::fill_placeholders(
                t,
                &[
                    ("col", &letter),
                    ("first", &first.to_string()),
                    ("last", &last.to_string()),
                ],
            ),
        }
    }

    /// Add the table over the header, the data and the totals row, if any.
    pub fn apply_table(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        data_rows: u32,
    ) -> PyResult<()> {
        // No columns, no table: like the autofilter, skipped on empty data.
        let Some(table) = self.table.as_ref().filter(|_| !headers.is_empty()) else {
            return Ok(());
        };
        if headers.iter().any(|h| h.is_empty()) {
            return Err(value_err(
                "table: every column needs a header, and one is empty; Excel would \
name it Column1 and the header cell would no longer match"
                    .into(),
            ));
        }
        let columns: Vec<_> = headers
            .iter()
            .enumerate()
            .map(|(col, header)| {
                let total = self
                    .totals
                    .iter()
                    .find(|(name, _)| name == header)
                    .map(|(_, cell)| {
                        let formula = self.total_formula(cell, col as u16, header, data_rows);
                        (cell, formula)
                    });
                let label = (col == 0 && total.is_none())
                    .then_some(self.totals_label.as_deref())
                    .flatten();
                crate::table::column(header, total.as_ref().map(|(c, f)| (*c, f.as_str())), label)
            })
            .collect();
        let table = table
            .clone()
            .set_columns(&columns)
            .set_total_row(self.has_totals());
        let last_row =
            self.first_data_row() + self.body_rows(data_rows) - 1 + u32::from(self.has_totals());
        worksheet
            .add_table(
                self.header_row,
                0,
                last_row,
                (headers.len() - 1) as u16,
                &table,
            )
            .map_err(|e| value_err(format!("table: {e}")))?;
        Ok(())
    }

    /// Write the totals row below the data. Skipped when there is no data,
    /// since a formula over an empty range (`=SUM(B2:B1)`) is not valid; a
    /// table always has a row to total.
    /// Refuse `totals_label` beside a total in the first column, which it
    /// would overwrite, once the headers are known and before any row is
    /// written.
    pub fn check_totals_label(&self, headers: &[String]) -> PyResult<()> {
        if let Some(label) = &self.totals_label {
            let len = label.chars().count();
            if len > 32_767 {
                return Err(value_err(format!(
                    "totals_label: the label is {len} characters, past the 32,767 Excel allows \
                     in a cell"
                )));
            }
        }
        let first = headers.first();
        if self.totals_label.is_some() && self.totals.iter().any(|(name, _)| Some(name) == first) {
            return Err(value_err(
                "totals_label would overwrite the totals formula in the first column; \
drop one of them or move the aggregate to another column"
                    .into(),
            ));
        }
        Ok(())
    }

    pub fn apply_totals(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        data_rows: u32,
        py: Python,
    ) -> PyResult<()> {
        self.apply_totals_with(worksheet, headers, data_rows, py, |_| None)
    }

    /// [`Self::apply_totals`], with `general` giving the General format of a
    /// column that took a datetime column format (see
    /// [`crate::worksheet::DateGuard::fmt`]): a count or a deviation of dates
    /// is not a date, so its cell must not inherit the column's format.
    pub fn apply_totals_with<'g>(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        data_rows: u32,
        py: Python,
        general: impl Fn(usize) -> Option<&'g Format>,
    ) -> PyResult<()> {
        if !self.has_totals() || self.body_rows(data_rows) == 0 {
            return Ok(());
        }
        let row = self.first_data_row() + self.body_rows(data_rows);
        if row > crate::errors::LAST_ROW {
            return Err(value_err(format!(
                "totals_row: the totals row would go on row {}, past Excel's last row \
                 ({}); lower header_row or write fewer rows",
                row as u64 + 1,
                crate::errors::LAST_ROW + 1
            )));
        }

        // A cell's own format replaces its row's, so the row's goes into it.
        let totals_fmt = self
            .totals_format
            .as_ref()
            .map(|f| crate::excel_write::with_row_format(f, self.row_format(row)));

        let what = format!("totals_row on sheet '{}'", worksheet.name());
        for (name, function) in &self.totals {
            let Some(col) = crate::options::column_index(headers, name, &what, py)? else {
                continue;
            };
            let formula = self.total_formula(function, col as u16, name, data_rows);
            let not_a_date = matches!(
                function,
                TotalsCell::Aggregate("COUNT" | "PRODUCT" | "STDEV")
            );
            let general = not_a_date
                .then(|| general(col))
                .flatten()
                .map(|g| crate::excel_write::with_row_format(g, self.row_format(row)));
            match totals_fmt.as_ref().or(general.as_ref()) {
                Some(fmt) => worksheet
                    .write_formula_with_format(row, col as u16, formula.as_str(), fmt)
                    .map_err(xlsx_err)?,
                None => worksheet
                    .write_formula(row, col as u16, formula.as_str())
                    .map_err(xlsx_err)?,
            };
        }

        // check_totals_label has refused a label beside a first-column total.
        if let Some(label) = &self.totals_label {
            match &totals_fmt {
                Some(fmt) => worksheet
                    .write_string_with_format(row, 0, label, fmt)
                    .map_err(xlsx_err)?,
                None => worksheet.write_string(row, 0, label).map_err(xlsx_err)?,
            };
        }
        Ok(())
    }
}

/// Read a `{row_index: value}` mapping into a sorted `Vec<(u32, T)>`.
fn row_keyed<T>(
    spec: Option<&Bound<'_, PyAny>>,
    what: &str,
    mut convert: impl FnMut(u32, &Bound<'_, PyAny>) -> PyResult<T>,
) -> PyResult<Vec<(u32, T)>> {
    let Some(spec) = spec else {
        return Ok(Vec::new());
    };
    let dict = spec
        .cast::<PyDict>()
        .map_err(|_| value_err(format!("{what} must be a dict keyed by row index")))?;
    let mut out = Vec::with_capacity(dict.len());
    for (key, val) in dict.iter() {
        let row: u32 = key
            .extract()
            .ok()
            .filter(|_| !crate::options::is_bool(&key))
            .ok_or_else(|| {
                value_err(format!(
                    "{what}: row index must be a non-negative int, not {key}"
                ))
            })?;
        if row > LAST_ROW {
            return Err(value_err(format!(
                "{what}: row {row} is past Excel's last row (1048575, counted from 0)"
            )));
        }
        out.push((row, convert(row, &val)?));
    }
    out.sort_by_key(|(row, _)| *row);
    Ok(out)
}

/// Build a [`SheetLayout`] from the Python-side arguments, rejecting anything
/// constant-memory mode would otherwise drop without raising.
#[allow(clippy::too_many_arguments)]
pub fn resolve_layout(
    header_row: u32,
    merge_ranges: Option<&Bound<'_, PyAny>>,
    row_heights: Option<&Bound<'_, PyAny>>,
    row_formats: Option<&Bound<'_, PyAny>>,
    banded_rows: Option<String>,
    autofilter: Option<&Bound<'_, PyAny>>,
    totals_row: Option<&Bound<'_, PyAny>>,
    totals_label: Option<String>,
    totals_format: Option<Format>,
    na_text: Option<String>,
    inf_text: Option<String>,
    page_setup: Option<&Bound<'_, PyAny>>,
    conditional_formats: Option<&Bound<'_, PyAny>>,
    sheet_view: Option<&Bound<'_, PyAny>>,
    ignore_errors: Option<&Bound<'_, PyAny>>,
    data_validations: Option<&Bound<'_, PyAny>>,
    outline: Option<&Bound<'_, PyAny>>,
    notes: Option<&Bound<'_, PyAny>>,
    note_columns: Option<&Bound<'_, PyAny>>,
    cells: Option<&Bound<'_, PyAny>>,
    images: Option<&Bound<'_, PyAny>>,
    textboxes: Option<&Bound<'_, PyAny>>,
    buttons: Option<&Bound<'_, PyAny>>,
    sparklines: Option<&Bound<'_, PyAny>>,
    charts: Option<&Bound<'_, PyAny>>,
    table: Option<&Bound<'_, PyAny>>,
) -> PyResult<SheetLayout> {
    let buttons_off = table
        .and_then(|t| t.cast::<PyDict>().ok())
        .and_then(|d| d.get_item("autofilter").ok().flatten())
        .is_some_and(|v| v.extract::<bool>().is_ok_and(|on| !on));
    let table = crate::table::parse(table)?;
    let crate::filter::Autofilter {
        on: autofilter,
        conditions: filters,
    } = crate::filter::parse(autofilter, na_text.as_deref(), inf_text.as_deref())?;
    if table.is_some() && autofilter && buttons_off {
        return Err(value_err(
            "autofilter cannot go over a table, even one with its own filter buttons off; \
drop autofilter"
                .into(),
        ));
    }
    if table.is_some() && autofilter {
        return Err(value_err(
            "a table puts its own filter buttons on the header row, so autofilter would \
overlap it; drop autofilter, or pass table={\"autofilter\": False} for a table without them"
                .into(),
        ));
    }
    let mut totals = Vec::new();
    if let Some(spec) = totals_row {
        let dict = spec.cast::<PyDict>().map_err(|_| {
            value_err("totals_row must be a dict of {column name: aggregate}".into())
        })?;
        for (key, val) in dict.iter() {
            let column = crate::options::key_str(&key, "totals_row")?;
            let name: String = val.extract().map_err(|_| {
                value_err("totals_row values must be aggregate names or formulas".into())
            })?;
            // A leading '=' marks a raw formula; anything else must name a
            // known aggregate, so a typo raises instead of writing a literal.
            let cell = if name.trim_start().starts_with('=') {
                let name = name.trim_start().to_string();
                crate::formula::check_formula(&name, &format!("totals_row['{column}']"))?;
                crate::formula::check_placeholders(
                    &name,
                    &["col", "first", "last"],
                    &format!("totals_row['{column}']"),
                )?;
                TotalsCell::Formula(name)
            } else {
                TotalsCell::Aggregate(excel_function(&name).ok_or_else(|| {
                    value_err(format!(
                        "totals_row: unknown aggregate '{name}' for column '{column}' \
(valid: sum, average, count, min, max, product, stdev; or a formula starting with '=')"
                    ))
                })?)
            };
            totals.push((column, cell));
        }
    }

    let mut merges: Vec<(u32, u16, u32, u16, crate::cells::Value, Option<Format>)> = Vec::new();
    if let Some(spec) = merge_ranges {
        let list: Vec<Bound<'_, PyAny>> = spec.extract().map_err(|_| {
            value_err("merge_ranges must be a list of (first_row, first_col, last_row, last_col, value[, format]) tuples".into())
        })?;
        for item in list {
            let parts: Vec<Bound<'_, PyAny>> = item.extract().map_err(|_| {
                value_err("each merge range must be a tuple/list of 5 or 6 items".into())
            })?;
            if parts.len() < 5 || parts.len() > 6 {
                return Err(value_err(format!(
                    "each merge range needs 5 or 6 items (first_row, first_col, last_row, last_col, value[, format]), got {}",
                    parts.len()
                )));
            }
            let at = |i: usize, key: &str| -> PyResult<u32> {
                crate::options::num_as(&parts[i], key, "merge_ranges")
            };
            let (r1, c1, r2, c2) = (
                at(0, "first_row")?,
                at(1, "first_col")?,
                at(2, "last_row")?,
                at(3, "last_col")?,
            );
            if r2 < r1 || c2 < c1 {
                return Err(value_err(format!(
                    "merge range ({r1}, {c1}, {r2}, {c2}) is inverted: last_row/last_col must not precede first_row/first_col"
                )));
            }
            if c2 as usize > LAST_COL {
                return Err(value_err(format!(
                    "merge range ({r1}, {c1}, {r2}, {c2}) reaches column {c2}, past Excel's last column, 16383"
                )));
            }
            let (c1, c2) = (c1 as u16, c2 as u16);
            if (r1, c1) == (r2, c2) {
                return Err(value_err(format!(
                    "merge range ({r1}, {c1}, {r2}, {c2}) is a single cell, which Excel cannot merge; \
use cells= for one cell"
                )));
            }
            if let Some(m) = merges
                .iter()
                .find(|m| r1 <= m.2 && m.0 <= r2 && c1 <= m.3 && m.1 <= c2)
            {
                return Err(value_err(format!(
                    "merge range ({r1}, {c1}, {r2}, {c2}) overlaps ({}, {}, {}, {})",
                    m.0, m.1, m.2, m.3
                )));
            }
            // A merge can only be written before the rows it covers are
            // flushed, and headers/data start at `header_row`.
            if r2 >= header_row {
                return Err(value_err(format!(
                    "merge range ({r1}, {c1}, {r2}, {c2}) reaches row {r2}, but the header row is {header_row} and data follows it. \
Merged ranges must sit strictly above the header row — raise header_row to at least {} to make room.",
                    r2 + 1
                )));
            }
            let value = crate::cells::value_or_text(
                &parts[4],
                &format!("merge range ({r1}, {c1}, {r2}, {c2})"),
            )?;
            let fmt = match parts.get(5) {
                Some(f) if !f.is_none() => Some(
                    f.extract::<crate::format::Format>()
                        .map_err(|_| {
                            value_err("merge range format must be a Format object".into())
                        })?
                        .inner,
                ),
                _ => None,
            };
            merges.push((r1, c1, r2, c2, value, fmt));
        }
    }

    let cells = crate::cells::Cells::from_py(cells)?;
    let spans: Vec<_> = merges.iter().map(|m| (m.0, m.1, m.2, m.3)).collect();
    cells.check_merges(&spans)?;
    // Parsed again per palette; checked here so a bad colour raises with no
    // rows too, not only once there is a row to band.
    if let Some(color) = &banded_rows {
        crate::format::parse_color(color)
            .map_err(|e| value_err(format!("banded_rows: {}", crate::options::message(&e))))?;
    }

    let heights = row_keyed(row_heights, "row_heights", |row, v| {
        let h: f64 = v
            .extract()
            .ok()
            .filter(|_| !crate::options::is_bool(v))
            .ok_or_else(|| value_err(format!("row_heights[{row}] must be a number, not {v}")))?;
        // NaN rounds to a 0-pixel row, which the crate hides; Excel's
        // tallest row is 409 points.
        if !(0.0..=409.0).contains(&h) {
            return Err(value_err(format!(
                "row_heights[{row}] must be a height from 0 to 409 points, got {h}"
            )));
        }
        Ok(h)
    })?;

    let formats = row_keyed(row_formats, "row_formats", |_, v| {
        Ok(v.extract::<crate::format::Format>()
            .map_err(|_| value_err("row_formats values must be Format objects".into()))?
            .inner)
    })?;

    Ok(SheetLayout {
        header_row,
        merges,
        row_heights: heights,
        row_formats: formats,
        band_color: banded_rows,
        autofilter,
        unfilterable: crate::filter::Unfilterable::new(!filters.is_empty()),
        filters,
        totals,
        totals_label,
        totals_format,
        na_text,
        inf_text,
        page: crate::page_setup::PageSetup::from_py(page_setup)?,
        view: crate::sheet_view::SheetView::from_py(sheet_view)?,
        ignore: crate::ignore_errors::IgnoreErrors::from_py(ignore_errors)?,
        validations: crate::data_validation::DataValidations::from_py(data_validations)?,
        outline: crate::outline::Outline::from_py(outline)?,
        notes: crate::notes::Notes::from_py(notes)?,
        note_columns: crate::notes::NoteColumns::from_py(note_columns)?,
        cells,
        images: crate::images::Images::from_py(images)?,
        textboxes: crate::textboxes::Textboxes::from_py(textboxes)?,
        buttons: crate::buttons::Buttons::from_py(buttons)?,
        sparklines: crate::sparklines::Sparklines::from_py(sparklines)?,
        charts: crate::charts::Charts::from_py(charts)?,
        conditional: crate::conditional_format::ConditionalFormats::from_py(conditional_formats)?,
        table,
        big_ints: Default::default(),
    })
}
