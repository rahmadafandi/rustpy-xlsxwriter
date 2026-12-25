use pyo3::prelude::*;
use pyo3::types::{PyDate, PyDateTime, PyInt, PyString, PyTime};
use pyo3::{Py, PyAny, Python};
use rust_xlsxwriter::Format;
use std::collections::HashMap;

use crate::data_types::{FreezePanesConfig, WorksheetData};
use crate::dataframe::write_dataframe;
use crate::datetime::{py_calendar_err, py_date_to_excel, py_datetime_to_excel, py_time_to_excel};
use crate::errors::{
    aware_column_err, check_column_count, row_limit_err, xlsx_err, LAST_COL, LAST_ROW,
};
use crate::errors::{string_err, Loc};
use crate::excel_write::{write_all_headers, write_num, write_opt, write_url_or_text, NumReps};
use crate::value_cascade::ColType;
use crate::value_cascade::{classify_and_write, try_cached, CellWriter};
use crate::workbook_io::save_workbook;

/// Run `rustpy_xlsxwriter._timezones.local_wall_clock` on a frame; see that
/// module for why the conversion is done in Python. `None` means the object
/// is not a DataFrame the helper can convert.
fn local_wall_clock(
    py: Python,
    frame: &Py<PyAny>,
    positions: Option<Vec<usize>>,
) -> PyResult<Option<Py<PyAny>>> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("local_wall_clock")?
            .unbind())
    })?;
    let out = helper.call1(py, (frame, positions))?;
    Ok((!out.is_none(py)).then_some(out))
}

/// [`CellWriter`] sink that writes one Python scalar to an Excel cell.
///
/// `col_override` is an explicit per-column `Format` (from `column_formats`).
/// When `Some`, it wins over `float_fmt` for numeric cells and over
/// `datetime_fmt` for datetime cells. The detection order lives in
/// [`crate::value_cascade`]; this only encodes the per-type Excel action.
pub(crate) struct ExcelCell<'a> {
    pub(crate) worksheet: &'a mut rust_xlsxwriter::Worksheet,
    pub(crate) row: u32,
    pub(crate) col: u16,
    /// Format for cells that otherwise carry none (strings, bools, blanks).
    /// Only set on banded rows.
    pub(crate) text_fmt: Option<&'a Format>,
    pub(crate) float_fmt: Option<&'a Format>,
    pub(crate) datetime_fmt: &'a Format,
    /// Format for time-of-day cells, attached to each one: a column of times
    /// gets no column format, so there is nothing for the cell to inherit.
    pub(crate) time_fmt: &'a Format,
    pub(crate) col_override: Option<&'a Format>,
    /// What each column has held so far; see [`DateCol`].
    pub(crate) date_cols: &'a mut [DateCol],
    /// When banding is on, datetimes are formatted per cell instead of via a
    /// one-shot column format — a column format is fixed for every row and so
    /// cannot alternate.
    pub(crate) per_cell_datetime: bool,
    /// Text for NaN and the infinities; see [`crate::excel_write::NumReps`].
    pub(crate) reps: crate::excel_write::NumReps<'a>,
    /// This column was listed in `url_columns`, so strings become links.
    pub(crate) is_url: bool,
    /// The sheet's headers, and the record index on the records path, for an
    /// error that has to say where a value came from. Both are set once per
    /// row, so naming the source costs nothing until something fails.
    pub(crate) headers: &'a [String],
    pub(crate) record: Option<usize>,
    /// Display text for the link, when `url_columns` named a text column.
    /// Owned: it comes from another cell of the same row, whose Python object
    /// does not outlive the lookup. One allocation per link cell, and link
    /// columns are few.
    pub(crate) url_text: Option<String>,
    pub(crate) big_ints: &'a crate::excel_write::BigInts,
    pub(crate) unfilterable: &'a crate::filter::Unfilterable,
    /// The row has a `row_formats` entry, merged into the formats above. A
    /// datetime is then formatted on the cell, so the merged format never
    /// becomes the column's.
    pub(crate) row_fmt: Option<&'a Format>,
    /// The column format a datetime column gets: the plain (unbanded) row's,
    /// so a cell that inherits it, a totals cell say, shows a date even when
    /// the data rows carry their formats themselves.
    pub(crate) column_datetime: &'a Format,
    /// General for a number after the column's datetimes; see [`DateCol`].
    /// Merged with the row's format on a `row_formats` row.
    pub(crate) general: &'a Format,
}

/// What a column of Python objects has held so far.
///
/// A datetime column gets its format as a column format, which is cheaper
/// than a format on every cell. But an unformatted cell inherits the column
/// format, so a number in the same column would show as a date. A column
/// that held numbers before its first datetime therefore formats each
/// datetime instead, and a number after the column format is set carries an
/// explicit General.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(crate) enum DateCol {
    #[default]
    Fresh,
    Numbers,
    Dates,
}

/// General for what the sheet writes outside the data in a column that took
/// a datetime column format: the header, `cells` and merge values. A cell
/// with no format of its own inherits the column's, so a number among them
/// would show as a date. Bold in an `index_columns` column, as the column is.
pub(crate) struct DateGuard {
    /// The columns whose datetime format is the sheet's own, not one from
    /// `column_formats`, which they are meant to inherit.
    dates: Vec<bool>,
    index: Vec<bool>,
    general: Format,
    bold: Format,
}

impl DateGuard {
    pub(crate) fn new(
        dates: Vec<bool>,
        index_columns: Option<&Vec<String>>,
        headers: &[String],
    ) -> Self {
        let general = Format::new().set_num_format("General");
        DateGuard {
            dates,
            index: headers
                .iter()
                .map(|h| index_columns.is_some_and(|names| names.contains(h)))
                .collect(),
            bold: general.clone().set_bold(),
            general,
        }
    }

    /// The format for an unformatted cell of column `col`, or `None` when it
    /// can inherit the column's.
    pub(crate) fn fmt(&self, col: usize) -> Option<&Format> {
        if !self.dates.get(col).copied().unwrap_or(false) {
            return None;
        }
        Some(if self.index.get(col).copied().unwrap_or(false) {
            &self.bold
        } else {
            &self.general
        })
    }

    /// Rewrite the header cells of the guarded columns, when the header
    /// carries no format: neither its own nor bold nor its row's.
    pub(crate) fn headers(
        &self,
        worksheet: &mut rust_xlsxwriter::Worksheet,
        layout: &crate::layout::SheetLayout,
        headers: &[String],
        bold_headers: bool,
        header_format: Option<&crate::format::Format>,
    ) -> PyResult<()> {
        let row = layout.header_row;
        if bold_headers || header_format.is_some() || layout.row_format(row).is_some() {
            return Ok(());
        }
        for (col, header) in headers.iter().enumerate() {
            if let Some(fmt) = self.fmt(col) {
                write_opt(worksheet, row, col as u16, header.as_str(), Some(fmt))?;
            }
        }
        Ok(())
    }

    /// Rewrite the guarded `cells` and merge values. Only on a buffered
    /// sheet: in constant-memory mode those rows went out before any
    /// datetime column format was set, and `cells` below the header make
    /// the sheet buffered.
    pub(crate) fn cells(
        &self,
        worksheet: &mut rust_xlsxwriter::Worksheet,
        layout: &crate::layout::SheetLayout,
    ) -> PyResult<()> {
        layout
            .cells
            .keep_general(worksheet, |col| self.fmt(col), layout)?;
        for (row, col, _, _, value, fmt) in &layout.merges {
            let guard = self.fmt(usize::from(*col));
            if let (None, Some(g)) = (fmt, guard) {
                let row_fmt = layout.row_format(*row);
                crate::cells::keep_general(
                    worksheet,
                    *row,
                    *col,
                    value,
                    g,
                    row_fmt,
                    layout.reps(),
                )?;
            }
        }
        Ok(())
    }
}

/// The Arrow types `arrow_writer::set_datetime_column_formats` gives the
/// datetime column format, a dictionary of them included.
pub(crate) fn is_date_type(dt: &arrow_schema::DataType) -> bool {
    use arrow_schema::DataType;
    let dt = match dt {
        DataType::Dictionary(_, value) => value.as_ref(),
        dt => dt,
    };
    matches!(
        dt,
        DataType::Date32 | DataType::Date64 | DataType::Timestamp(_, _)
    )
}

/// Which of `headers` are `index_columns`, paired with the bold format their
/// cells take; `None` when there are none.
pub(crate) fn index_mask<'f>(
    index_columns: Option<&Vec<String>>,
    headers: &[String],
    bold: &'f Format,
) -> Option<(Vec<bool>, &'f Format)> {
    let names = index_columns?;
    Some((headers.iter().map(|h| names.contains(h)).collect(), bold))
}

impl<'a> ExcelCell<'a> {
    /// Step to column `col`, taking its formats from the row's palette: the
    /// column override (which wins over float_fmt / datetime_fmt), and the
    /// bold twin for an `index_columns` column, whose datetime column format
    /// is then bold too.
    fn select(
        &mut self,
        pal: &'a crate::format::RowPalette,
        plain: &'a crate::format::RowPalette,
        col: usize,
        banding: bool,
    ) {
        let p = pal.for_col(col);
        let q = plain.for_col(col);
        self.column_datetime = q.col(col).unwrap_or(&q.datetime);
        self.col = col as u16;
        self.col_override = p.col(col);
        self.text_fmt = p.text.as_ref();
        self.float_fmt = p.float.as_ref();
        self.datetime_fmt = &p.datetime;
        self.time_fmt = &p.time;
        self.general = &p.general;
        self.per_cell_datetime = banding;
    }

    fn put_datetime(&mut self, excel_dt: &rust_xlsxwriter::ExcelDateTime) -> PyResult<()> {
        self.unfilterable.mark(self.col);
        let fmt = self.col_override.unwrap_or(self.datetime_fmt);
        let state = &mut self.date_cols[self.col as usize];
        let first = *state == DateCol::Fresh;
        if first {
            *state = DateCol::Dates;
        }
        if self.per_cell_datetime || self.row_fmt.is_some() || *state == DateCol::Numbers {
            self.worksheet
                .write_datetime_with_format(self.row, self.col, excel_dt, fmt)
                .map_err(xlsx_err)?;
        } else {
            self.worksheet
                .write_datetime(self.row, self.col, excel_dt)
                .map_err(xlsx_err)?;
        }
        // After the write: in constant-memory mode that flushes the header
        // row, which would otherwise take the column's date format too. The
        // cell's own row is still open, so it takes the format.
        if first {
            self.worksheet
                .set_column_format(self.col, self.column_datetime)
                .map_err(xlsx_err)?;
        }
        Ok(())
    }

    /// The format for a number cell, given the one it would carry.
    fn num_fmt(&mut self, fmt: Option<&'a Format>) -> Option<&'a Format> {
        if fmt.is_some() {
            return fmt;
        }
        let state = &mut self.date_cols[self.col as usize];
        match *state {
            DateCol::Dates => Some(self.general),
            DateCol::Fresh => {
                *state = DateCol::Numbers;
                None
            }
            DateCol::Numbers => None,
        }
    }

    fn put_string(&mut self, s: &str) -> PyResult<()> {
        // The crate writes an empty string as a blank cell.
        if s.is_empty() {
            self.unfilterable.mark_blank(self.col);
        }
        if self.is_url && !s.is_empty() {
            return write_url_or_text(
                self.worksheet,
                self.row,
                self.col,
                s,
                // A column format has to win here exactly as it does for a
                // plain string.
                self.col_override,
                self.text_fmt.or(self.row_fmt),
                self.url_text.as_deref(),
            )
            .map_err(|e| string_err(e, s, self.loc()));
        }
        // The column format wins on a band row too, as it does for numbers.
        write_opt(
            self.worksheet,
            self.row,
            self.col,
            s,
            self.col_override.or(self.text_fmt),
        )
        .map_err(|e| string_err(e, s, self.loc()))
    }
}

impl CellWriter for ExcelCell<'_> {
    fn loc(&self) -> Loc<'_> {
        let name = self
            .headers
            .get(self.col as usize)
            .map_or("?", String::as_str);
        match self.record {
            Some(index) => Loc::Record { index, key: name },
            None => Loc::Column(name),
        }
    }

    fn date_range_err(&self, value: &str) -> PyErr {
        crate::datetime::calendar_err(self.loc(), value)
    }

    fn write_none(&mut self) -> PyResult<()> {
        self.put_string(self.reps.na_text())
    }

    fn write_str(&mut self, s: &str) -> PyResult<()> {
        self.put_string(s)
    }

    fn write_bool(&mut self, b: bool) -> PyResult<()> {
        self.unfilterable.mark(self.col);
        write_opt(
            self.worksheet,
            self.row,
            self.col,
            b,
            self.col_override.or(self.text_fmt),
        )
    }

    fn write_float(&mut self, f: f64) -> PyResult<()> {
        // NaN and the infinities are written as text.
        if f.is_finite() {
            self.unfilterable.mark_number(self.col);
        } else if self.reps.text_for(f).is_none_or(|t| t.is_empty()) {
            self.unfilterable.mark_blank(self.col);
        }
        let fmt = self.num_fmt(self.col_override.or(self.float_fmt));
        write_num(self.worksheet, self.row, self.col, f, fmt, self.reps)
    }

    fn write_int(&mut self, i: &Bound<'_, PyInt>) -> PyResult<()> {
        // On a band row `text_fmt` carries the fill, so an unformatted integer
        // column still gets shaded.
        let fmt = self.num_fmt(self.col_override.or(self.text_fmt));
        // Past 2^53 it goes in as text, which a text filter matches.
        if self
            .big_ints
            .write_py(self.worksheet, self.row, self.col, i.as_any(), fmt)?
        {
            self.unfilterable.mark_number(self.col);
        }
        Ok(())
    }

    fn write_datetime(&mut self, dt: &Bound<'_, PyDateTime>) -> PyResult<()> {
        match py_datetime_to_excel(dt)? {
            Some(excel_dt) => self.put_datetime(&excel_dt),
            None => Err(py_calendar_err(dt.as_any(), self.loc())),
        }
    }

    fn write_date(&mut self, d: &Bound<'_, PyDate>) -> PyResult<()> {
        match py_date_to_excel(d)? {
            Some(excel_dt) => self.put_datetime(&excel_dt),
            None => Err(py_calendar_err(d.as_any(), self.loc())),
        }
    }

    fn write_decimal(&mut self, d: &Bound<'_, PyAny>) -> PyResult<()> {
        // Excel has no decimal type; the nearest float is all a cell holds.
        // Only a signalling NaN refuses `float()`, and it is a NaN all the
        // same.
        self.write_float(d.extract().unwrap_or(f64::NAN))
    }

    fn write_rich(&mut self, r: &crate::rich_text::RichText) -> PyResult<()> {
        r.write(
            self.worksheet,
            self.row,
            self.col,
            self.col_override.or(self.text_fmt),
        )
        .map_err(|e| string_err(e, &r.plain(), self.loc()))
    }

    fn write_time(&mut self, t: &Bound<'_, PyTime>) -> PyResult<()> {
        let excel_time = py_time_to_excel(t)?;
        self.unfilterable.mark(self.col);
        let fmt = self.col_override.unwrap_or(self.time_fmt);
        self.worksheet
            .write_datetime_with_format(self.row, self.col, &excel_time, fmt)
            .map_err(xlsx_err)?;
        Ok(())
    }
}

#[allow(clippy::too_many_arguments)]
fn write_worksheet_content(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    records: &WorksheetData,
    password: Option<&String>,
    freeze_row: Option<u32>,
    freeze_col: Option<u16>,
    float_format: Option<&String>,
    datetime_format: Option<&String>,
    index_columns: Option<&Vec<String>>,
    autofit: bool,
    bold_headers: bool,
    column_width: Option<f64>,
    column_widths: Option<&Bound<'_, PyAny>>,
    column_formats: Option<&Bound<'_, PyAny>>,
    header_format: Option<&crate::format::Format>,
    layout: &crate::layout::SheetLayout,
    url_columns: Option<&Bound<'_, PyAny>>,
    formula_columns: Option<&Bound<'_, PyAny>>,
    columns: Option<&Vec<String>>,
    buffered: bool,
    py: Python,
) -> PyResult<(Vec<String>, u32)> {
    let float_fmt = float_format.map(|s| Format::new().set_num_format(s));
    let dt_fmt_str = datetime_format
        .map(|s| s.as_str())
        .unwrap_or("yyyy-mm-ddThh:mm:ss");
    let datetime_fmt = Format::new().set_num_format(dt_fmt_str);
    // Before any row is written, so a bad value costs no export.
    if freeze_row.is_some_and(|r| r > LAST_ROW) || freeze_col.is_some_and(|c| c as usize > LAST_COL)
    {
        return Err(crate::options::value_err(format!(
            "freeze panes at row {}, column {} are past Excel's last row {LAST_ROW} or column \
             {LAST_COL}",
            freeze_row.unwrap_or(0),
            freeze_col.unwrap_or(0)
        )));
    }
    let bold_fmt = Format::new().set_bold();
    let mut final_headers: Vec<String> = Vec::new();
    // Number of data rows written, needed for the autofilter range.
    let mut data_rows: u32 = 0;
    // The columns that took the sheet's datetime column format; see
    // [`DateGuard`].
    let mut date_mask: Vec<bool> = Vec::new();

    // Merges, row heights and row formats must all land before the first data
    // cell — constant-memory mode cannot revisit a flushed row.
    layout.apply(worksheet)?;
    let formula_cols = crate::formula::resolve_formula_columns(formula_columns)?;
    layout.check_filters(&formula_cols)?;
    // Applies to every formula this sheet writes, so it must be set before any
    // of them. The crate's default cached result is 0, which readers that trust
    // the cache take at face value — `pandas.read_excel` reports 0, and
    // LibreOffice displays 0 instead of recalculating. An empty result reads
    // back as "not computed" and forces a recalculation on open.
    worksheet.set_formula_result_default("");
    let first_data_row = layout.first_data_row();
    let header_row = layout.header_row;
    let banding = layout.band_color.is_some();
    let write_df = |worksheet: &mut rust_xlsxwriter::Worksheet,
                    df: &Py<PyAny>,
                    polars: bool,
                    final_headers: &mut Vec<String>,
                    data_rows: &mut u32,
                    date_mask: &mut Vec<bool>| {
        write_dataframe(
            worksheet,
            py,
            df,
            final_headers,
            data_rows,
            date_mask,
            column_formats,
            float_fmt.as_ref(),
            &datetime_fmt,
            bold_headers,
            &bold_fmt,
            index_columns,
            header_format,
            layout,
            url_columns,
            &formula_cols,
            columns,
            polars,
        )
    };

    match records {
        WorksheetData::ArrowDataFrame(stream_obj) => {
            // Aware datetime columns become their local wall clock, the rule
            // the object path follows already. This pass reads the frame's
            // schema or dtypes only, and returns a naive frame untouched.
            let mut frame =
                local_wall_clock(py, stream_obj, None)?.unwrap_or_else(|| stream_obj.clone_ref(py));
            // Producing the stream can fail even though the object advertises
            // `__arrow_c_stream__` — pandas raises ImportError when pyarrow is
            // not installed, and an all-Null empty frame has no Arrow type. The
            // reader is therefore built up front: while nothing has been
            // written yet, falling back to the column-by-column writer is safe.
            // Once batches start landing a failure has to propagate, because
            // re-writing from the top would duplicate rows.
            let mut reader = crate::arrow_ffi::stream_to_reader(&frame, py);
            // A column the writer cannot represent is the data's problem, not
            // this path's, so it raises here rather than falling back: the
            // fallback would write it as whatever `str()` makes of it.
            // An unknown name in `columns` is the caller's mistake too, and the
            // fallback would only raise it again later.
            let mut misread = false;
            let selected: Option<Vec<usize>> = match &reader {
                Ok(reader) => {
                    let schema = reader.schema();
                    let selected = crate::arrow_writer::select_data_columns(
                        stream_obj.bind(py),
                        &schema,
                        columns,
                        &layout.note_columns.sources(),
                    )?;
                    crate::arrow_writer::check_schema(&schema, selected.as_deref())?;
                    misread = crate::arrow_writer::check_object_timestamps(
                        stream_obj.bind(py),
                        &schema,
                        selected.as_deref(),
                        crate::datetime::calendar_err,
                    )?;
                    layout
                        .unfilterable
                        .mark_schema(&schema, selected.as_deref());
                    for source in layout.note_columns.sources() {
                        let idx = schema.index_of(source).expect("checked by select_indices");
                        crate::arrow_writer::check_text_column(&schema, idx)?;
                    }
                    selected
                }
                Err(_) => None,
            };
            if misread {
                reader = Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(
                    "pyarrow would export a value wrongly",
                ));
            }
            // An aware column the dtype pass could not see: a pandas object
            // column of aware datetimes, or an Arrow stream that is not a
            // DataFrame at all. Only this case exports the frame twice.
            let aware = match &reader {
                Ok(r) => {
                    crate::arrow_writer::aware_timestamp_columns(&r.schema(), selected.as_deref())
                }
                Err(_) => Vec::new(),
            };
            if !aware.is_empty() {
                // By position: pyarrow names a tuple or bytes label unlike
                // `str()`. Data fields come first, in frame order, so the
                // first field of a name is the frame's column.
                let schema = reader.as_ref().expect("aware is empty otherwise").schema();
                let positions = aware
                    .iter()
                    .map(|(n, _)| schema.index_of(n).expect("a field of this schema"))
                    .collect();
                frame = local_wall_clock(py, &frame, Some(positions))?
                    .ok_or_else(|| aware_column_err(&aware))?;
                reader = crate::arrow_ffi::stream_to_reader(&frame, py);
                if let Ok(r) = &reader {
                    let left = crate::arrow_writer::aware_timestamp_columns(
                        &r.schema(),
                        selected.as_deref(),
                    );
                    if !left.is_empty() {
                        return Err(aware_column_err(&left));
                    }
                }
            }
            let stream_obj = &frame;
            // Set once the first batch is written. From then on a failure
            // must propagate, as the comment above says.
            let mut started = false;
            let arrow_ok = match reader {
                Err(stream_err) => Err(stream_err),
                Ok(reader) => (|| -> PyResult<()> {
                    let schema = reader.schema();
                    final_headers = crate::columns::apply_selection(
                        schema
                            .fields()
                            .iter()
                            .map(|f| f.name().to_string())
                            .collect(),
                        selected.as_ref(),
                    );
                    crate::formula::append_formula_headers(&mut final_headers, &formula_cols)?;
                    check_column_count(worksheet, &final_headers)?;
                    let n_data_cols = final_headers.len() - formula_cols.len();
                    write_all_headers(
                        worksheet,
                        header_row,
                        &final_headers,
                        bold_headers,
                        &bold_fmt,
                        index_columns,
                        header_format.map(|h| &h.inner),
                        layout.row_format(layout.header_row),
                    )?;
                    layout.check_totals_label(&final_headers)?;

                    let mut current_row: u32 = layout.first_data_row();
                    let mut formats_set = false;

                    // Resolve per-column formats ONCE (after headers are known).
                    // Apply set_column_format BEFORE the first batch — constant memory mode requires
                    // column formats to be set before their data rows.
                    let col_formats: Vec<Option<crate::format::Format>> =
                        crate::format::resolve_column_formats(
                            column_formats,
                            &final_headers,
                            &worksheet.name(),
                            py,
                        )?;
                    let (plain, banded) = crate::format::build_palettes(
                        &col_formats,
                        float_fmt.as_ref(),
                        &datetime_fmt,
                        layout.band_color.as_deref(),
                        index_mask(index_columns, &final_headers, &bold_fmt),
                    )?;
                    let url_cols = crate::excel_write::resolve_url_columns(
                        url_columns,
                        &final_headers,
                        &worksheet.name(),
                        py,
                    )?;
                    // Note text comes from columns the projection drops, so
                    // it is read from the batch as it arrives.
                    let notes: Vec<(u16, usize)> = layout
                        .note_columns
                        .resolve(&final_headers, &worksheet.name(), py)?
                        .into_iter()
                        .map(|(col, source)| (col, schema.index_of(source).expect("checked")))
                        .collect();

                    for batch_result in reader {
                        let full = batch_result.map_err(crate::arrow_ffi::batch_read_err)?;
                        // Projection is an Arc clone per column, so the
                        // zero-copy path stays zero-copy.
                        let batch = match &selected {
                            Some(ix) => {
                                full.project(ix).map_err(crate::arrow_ffi::batch_read_err)?
                            }
                            None => full.clone(),
                        };
                        let rows = batch.num_rows() as u64;
                        if rows > 0 && u64::from(current_row) + rows - 1 > u64::from(LAST_ROW) {
                            return Err(row_limit_err(
                                worksheet,
                                LAST_ROW + 1,
                                layout.first_data_row(),
                            ));
                        }

                        if !formats_set {
                            // Auto datetime column formats first…
                            crate::arrow_writer::set_datetime_column_formats(
                                worksheet, &batch, &plain,
                            )?;
                            // …then explicit column_formats override them (and any other cols).
                            crate::format::apply_column_formats(worksheet, &plain)?;
                            date_mask = batch
                                .schema()
                                .fields()
                                .iter()
                                .enumerate()
                                .map(|(c, f)| is_date_type(f.data_type()) && plain.col(c).is_none())
                                .collect();
                            // The header row is still open in constant-memory
                            // mode, so it would take the date format too.
                            DateGuard::new(date_mask.clone(), index_columns, &final_headers)
                                .headers(
                                    worksheet,
                                    layout,
                                    &final_headers,
                                    bold_headers,
                                    header_format,
                                )?;
                            formats_set = true;
                        }

                        started = true;
                        crate::arrow_writer::write_arrow_batch(
                            worksheet,
                            &batch,
                            current_row,
                            &plain,
                            banded.as_ref(),
                            layout,
                            &url_cols,
                            &formula_cols,
                            n_data_cols,
                        )?;
                        for &(col, source) in &notes {
                            crate::arrow_writer::for_each_text(&full, source, |row, text| {
                                crate::notes::insert_text(
                                    worksheet,
                                    current_row + row as u32,
                                    col,
                                    text,
                                )
                            })?;
                        }

                        current_row += batch.num_rows() as u32;
                    }
                    data_rows = current_row - layout.first_data_row();
                    Ok(())
                })(),
            };

            if let Err(stream_err) = arrow_ok {
                if started || crate::errors::must_propagate(py, &stream_err) {
                    return Err(stream_err);
                }
                let df = stream_obj.bind(py);
                let polars = crate::dataframe::is_polars_frame(df)?;
                if !df.hasattr("columns")? || !df.hasattr("dtypes")? {
                    return Err(stream_err);
                }
                write_df(
                    worksheet,
                    stream_obj,
                    polars,
                    &mut final_headers,
                    &mut data_rows,
                    &mut date_mask,
                )?;
            }
        }

        WorksheetData::Records(records_list) => {
            // Propagate rather than skip: a non-iterable input used to
            // produce an empty sheet and report success.
            let rows = records_list.bind(py).try_iter().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "records must be an iterable of dicts, a DataFrame, or an Arrow stream",
                )
            })?;
            let mut headers_written = false;
            let mut col_types: Vec<ColType> = Vec::new();
            let mut date_cols: Vec<DateCol> = Vec::new();
            // Resolved once when headers are first seen; kept alive for the
            // entire row loop so we can hand out &Format borrows per cell.
            // `banded` is None unless the sheet asked for alternating rows.
            let mut palettes: Option<(
                crate::format::RowPalette,
                Option<crate::format::RowPalette>,
            )> = None;
            let mut url_cols: Vec<crate::excel_write::UrlCol> = Vec::new();
            let mut n_data_cols: usize = 0;
            // Data columns by name, for a record whose keys arrive in a
            // different order than the first one's. Formula columns are left
            // out: they are written from the layout, not from the record.
            let mut header_index: HashMap<String, usize> = HashMap::new();
            // The first record's key objects, for the pointer check below.
            let mut header_keys: Vec<Py<PyString>> = Vec::new();
            // The output column for each of the first record's key positions,
            // or `None` for a key `columns` leaves out. Without `columns` it
            // is the position itself.
            let mut pos_to_col: Vec<Option<usize>> = Vec::new();
            // Whether the sheet writes only some of the keys, so a key outside
            // the header is dropped rather than refused.
            let subset = columns.is_some();
            let note_sources = layout.note_columns.sources();
            let mut note_targets: Vec<(u16, &str)> = Vec::new();
            // Whether any record held each note column, so one no record
            // has is refused as a DataFrame refuses it.
            let mut note_seen: Vec<bool> = Vec::new();
            // Which columns the current record filled, tracked only when a
            // gap would show or a filter condition has to know of blanks.
            let fill_gaps = layout.reps().na.is_some() || banding || layout.unfilterable.on();
            let mut filled: Vec<bool> = Vec::new();

            let mut rows = rows.enumerate();
            loop {
                let (row_idx, row_obj) = match rows.next() {
                    Some((i, row)) => (i, Some(row?)),
                    None => (0, None),
                };
                let row_dict = row_obj
                    .as_ref()
                    .map(|row| {
                        row.cast::<pyo3::types::PyDict>().map_err(|_| {
                            let name = row
                                .get_type()
                                .name()
                                .map_or_else(|_| "?".into(), |n| n.to_string());
                            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                                "record {row_idx}: items in records must be dictionaries, \
                                 not {name}"
                            ))
                        })
                    })
                    .transpose()?;

                if !headers_written {
                    let mut keys: Vec<String> = Vec::new();
                    match row_dict {
                        Some(row_dict) => {
                            for key in row_dict.keys().iter() {
                                let key = key.cast_into::<PyString>().map_err(|e| {
                                    PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                                        "record {row_idx}: keys must be strings, not {}",
                                        e.into_inner()
                                            .repr()
                                            .map_or_else(|_| "?".into(), |r| r.to_string())
                                    ))
                                })?;
                                keys.push(key.to_str()?.to_owned());
                                header_keys.push(key.unbind());
                            }
                        }
                        // No records, but `columns` names the header, as an
                        // empty DataFrame's columns do.
                        None => match columns {
                            Some(names) => keys.clone_from(names),
                            None => break,
                        },
                    }
                    // Validated against the first record, the only one whose
                    // keys are known before the stream is consumed. A note
                    // column the first record leaves out is not an error:
                    // a missing value means no note.
                    let present: Vec<&str> = note_sources
                        .iter()
                        .copied()
                        .filter(|s| keys.iter().any(|k| k == s))
                        .collect();
                    let selected = crate::columns::select_indices(&keys, columns, &present)?;
                    pos_to_col = (0..keys.len())
                        .map(|p| match &selected {
                            Some(ix) => ix.iter().position(|&i| i == p),
                            None => Some(p),
                        })
                        .collect();
                    let mut headers = crate::columns::apply_selection(keys, selected.as_ref());
                    crate::formula::append_formula_headers(&mut headers, &formula_cols)?;
                    check_column_count(worksheet, &headers)?;
                    write_all_headers(
                        worksheet,
                        header_row,
                        &headers,
                        bold_headers,
                        &bold_fmt,
                        index_columns,
                        header_format.map(|h| &h.inner),
                        layout.row_format(layout.header_row),
                    )?;
                    layout.check_totals_label(&headers)?;
                    col_types.resize(headers.len(), ColType::Unknown);
                    date_cols.resize(headers.len(), DateCol::Fresh);
                    final_headers = headers.clone();
                    n_data_cols = headers.len() - formula_cols.len();
                    header_index = headers[..n_data_cols]
                        .iter()
                        .enumerate()
                        .map(|(i, name)| (name.clone(), i))
                        .collect();
                    // Resolve per-column formats ONCE and keep them for the whole loop.
                    // Apply set_column_format BEFORE writing data rows (constant memory mode).
                    let col_formats = crate::format::resolve_column_formats(
                        column_formats,
                        &final_headers,
                        &worksheet.name(),
                        py,
                    )?;
                    let built = crate::format::build_palettes(
                        &col_formats,
                        float_fmt.as_ref(),
                        &datetime_fmt,
                        layout.band_color.as_deref(),
                        index_mask(index_columns, &final_headers, &bold_fmt),
                    )?;
                    crate::format::apply_column_formats(worksheet, &built.0)?;
                    palettes = Some(built);
                    url_cols = crate::excel_write::resolve_url_columns(
                        url_columns,
                        &final_headers,
                        &worksheet.name(),
                        py,
                    )?;
                    note_targets =
                        layout
                            .note_columns
                            .resolve(&final_headers, &worksheet.name(), py)?;
                    note_seen = vec![false; note_targets.len()];
                    headers_written = true;
                }
                let Some(row_dict) = row_dict else { break };

                let row_u32 = match u32::try_from(row_idx)
                    .ok()
                    .and_then(|i| first_data_row.checked_add(i))
                {
                    Some(r) if r <= LAST_ROW => r,
                    _ => return Err(row_limit_err(worksheet, LAST_ROW + 1, first_data_row)),
                };
                let (plain, banded) = palettes
                    .as_ref()
                    .expect("palettes are built with the header row");
                let pal = if layout.is_banded(row_u32) {
                    banded.as_ref().unwrap_or(plain)
                } else {
                    plain
                };
                let merged;
                let pal = match layout.row_format(row_u32) {
                    Some(row_fmt) => {
                        merged = pal.with_row_format(row_fmt);
                        &merged
                    }
                    None => pal,
                };
                // Everything but `col`/`col_override` is fixed for the row,
                // so build the sink once and step it across the columns
                // rather than reassembling all nine fields per cell.
                let mut sink = ExcelCell {
                    worksheet: &mut *worksheet,
                    row: row_u32,
                    col: 0,
                    text_fmt: pal.text.as_ref(),
                    float_fmt: pal.float.as_ref(),
                    datetime_fmt: &pal.datetime,
                    time_fmt: &pal.time,
                    col_override: None,
                    date_cols: &mut date_cols,
                    per_cell_datetime: banding,
                    headers: &final_headers,
                    record: Some(row_idx),
                    url_text: None,
                    reps: layout.reps(),
                    is_url: false,
                    big_ints: &layout.big_ints,
                    unfilterable: &layout.unfilterable,
                    row_fmt: layout.row_format(row_u32),
                    column_datetime: &plain.datetime,
                    general: &pal.general,
                };

                if fill_gaps {
                    filled.clear();
                    filled.resize(n_data_cols, false);
                }
                // Iterate the dict directly (insertion order == header order)
                // to avoid allocating a fresh `values()` list per row.
                let mut items = crate::value_cascade::RecordItems::new(row_dict, row_idx);
                while let Some((pos, key, value)) = items.next()? {
                    // Same key object at the same position means the column is
                    // known from the position. Otherwise look it up by name.
                    let col = if header_keys.get(pos).is_some_and(|k| k.is(&key)) {
                        pos_to_col[pos]
                    } else {
                        let name = key.cast::<PyString>().map_err(|_| {
                            PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
                                "record {row_idx}: keys must be strings, not {}",
                                key.repr().map_or_else(|_| "?".into(), |r| r.to_string())
                            ))
                        })?;
                        let name = name.to_str()?;
                        match header_index.get(name) {
                            Some(&col) => Some(col),
                            // With `columns` the header is a chosen subset,
                            // so a key outside it is dropped on purpose, as
                            // is a note column, which is never a cell.
                            None if subset || note_sources.contains(&name) => None,
                            None => {
                                return Err(crate::options::value_err(format!(
                                    "record {row_idx}: no column '{name}'. The header comes \
                                     from the first record ({}), and a column cannot be added \
                                     once it has been written — give every record the same \
                                     keys, or pass a DataFrame.",
                                    final_headers[..n_data_cols].join(", ")
                                )))
                            }
                        }
                    };
                    let Some(col) = col else { continue };
                    if fill_gaps {
                        filled[col] = true;
                    }
                    let cached = col_types.get(col).copied().unwrap_or(ColType::Unknown);

                    sink.select(pal, plain, col, banding);
                    let url_col = url_cols.get(col).copied().unwrap_or_default();
                    sink.is_url = url_col.link;
                    // Display text lives in another column of this same row,
                    // so it is looked up here rather than in the sink. Only text is
                    // a label, as on the Arrow path; anything else shows the URL.
                    sink.url_text = match url_col.text_col {
                        Some(ti) => final_headers
                            .get(ti)
                            .and_then(|name| row_dict.get_item(name).ok().flatten())
                            .and_then(|v| v.cast_into::<PyString>().ok())
                            .map(|v| v.to_string_lossy().into_owned()),
                        None => None,
                    };

                    if !try_cached(&value, cached, &mut sink)? {
                        let detected = classify_and_write(&value, &mut sink)?;
                        if col < col_types.len() && col_types[col] == ColType::Unknown {
                            col_types[col] = detected;
                        }
                    }
                }
                // A key this record lacks is a missing value. Without na_rep or
                // banding the cell would be blank anyway, so it is skipped.
                if fill_gaps {
                    for col in (0..n_data_cols).filter(|&c| !filled[c]) {
                        sink.select(pal, plain, col, banding);
                        sink.is_url = false;
                        sink.write_none()?;
                    }
                }
                for (i, &(col, source)) in note_targets.iter().enumerate() {
                    if let Some(text) = row_dict.get_item(source)? {
                        note_seen[i] = true;
                        crate::notes::insert_py(worksheet, row_u32, col, &text)?;
                    }
                }
                if !formula_cols.is_empty() {
                    crate::formula::write_formula_row(
                        worksheet,
                        &formula_cols,
                        n_data_cols as u16,
                        row_u32,
                        first_data_row,
                        &pal.formula_fmts(n_data_cols, formula_cols.len()),
                    )?;
                }
                data_rows = row_idx as u32 + 1;
            }
            if let Some((plain, _)) = &palettes {
                date_mask = date_cols
                    .iter()
                    .enumerate()
                    .map(|(c, s)| *s == DateCol::Dates && plain.col(c).is_none())
                    .collect();
            }
            if let Some(i) = note_seen.iter().position(|seen| !seen && data_rows > 0) {
                return Err(crate::options::value_err(format!(
                    "note_columns on sheet '{}': '{}' is in no record",
                    worksheet.name(),
                    note_targets[i].1
                )));
            }
        }

        WorksheetData::PandasDataFrame(df) => {
            write_df(
                worksheet,
                df,
                false,
                &mut final_headers,
                &mut data_rows,
                &mut date_mask,
            )?;
        }
        WorksheetData::PolarsDataFrame(df) => {
            write_df(
                worksheet,
                df,
                true,
                &mut final_headers,
                &mut data_rows,
                &mut date_mask,
            )?;
        }
    }

    layout.cells.check_block(
        layout.header_row,
        layout.last_block_row(data_rows),
        &final_headers,
    )?;
    layout.cells.apply(
        worksheet,
        layout.first_data_row()..u32::MAX,
        layout.reps(),
        &layout.row_formats,
    )?;
    layout
        .big_ints
        .warn(&worksheet.name(), &final_headers, py)?;
    layout.apply_autofilter(worksheet, &final_headers, data_rows, py)?;
    layout
        .conditional
        .apply(worksheet, &final_headers, layout.header_row, data_rows, py)?;
    layout
        .ignore
        .apply(worksheet, &final_headers, layout.header_row, data_rows, py)?;
    layout
        .validations
        .apply(worksheet, &final_headers, layout.header_row, data_rows, py)?;
    layout
        .outline
        .apply_columns(worksheet, &final_headers, autofit, py)?;
    layout
        .notes
        .apply(worksheet, &final_headers, layout.header_row, py)?;
    layout
        .sparklines
        .apply(worksheet, &final_headers, layout.header_row, data_rows, py)?;
    layout
        .charts
        .apply(worksheet, &final_headers, layout.header_row, data_rows, py)?;
    if layout.table.is_some() {
        layout.apply_table(worksheet, &final_headers, data_rows)?;
        // add_table rewrites the header cells without their formats. The
        // column formats are in place already, so no index_columns again.
        write_all_headers(
            worksheet,
            layout.header_row,
            &final_headers,
            bold_headers,
            &bold_fmt,
            None,
            header_format.map(|h| &h.inner),
            layout.row_format(layout.header_row),
        )?;
    }
    if buffered {
        let guard = DateGuard::new(date_mask, index_columns, &final_headers);
        guard.headers(
            worksheet,
            layout,
            &final_headers,
            bold_headers,
            header_format,
        )?;
        guard.cells(worksheet, layout)?;
    }
    layout.apply_totals(worksheet, &final_headers, data_rows, py)?;

    if freeze_row.is_some() || freeze_col.is_some() {
        worksheet
            .set_freeze_panes(freeze_row.unwrap_or(0), freeze_col.unwrap_or(0))
            .map_err(xlsx_err)?;
    }

    if autofit {
        worksheet.autofit();
    }
    crate::column_widths::apply_column_widths(
        worksheet,
        &final_headers,
        column_width,
        column_widths,
        py,
    )?;
    // After the row heights and column widths, which `fit_to_cell` reads.
    layout.images.apply(
        worksheet,
        layout,
        &final_headers,
        autofit,
        column_width,
        column_widths,
    )?;

    if let Some(password) = password {
        worksheet.protect_with_password(password);
    }

    // What a chartsheet needs to read this sheet.
    Ok((final_headers, data_rows))
}

/// A list of column names. A str is a sequence of str to a type checker,
/// so it is refused by name rather than as an unextractable `Vec`.
fn column_names(v: Option<Bound<'_, PyAny>>, what: &str) -> PyResult<Option<Vec<String>>> {
    let Some(v) = v.filter(|v| !v.is_none()) else {
        return Ok(None);
    };
    if v.is_instance_of::<PyString>() {
        return Err(PyErr::new::<pyo3::exceptions::PyTypeError, _>(format!(
            "{what}: a list of column names, not a str"
        )));
    }
    Ok(Some(v.extract()?))
}

/// Name the sheet in an error about a data value, which names only the
/// record or column it came from: with several sheets that is not enough to
/// find it.
fn in_sheet(py: Python, e: PyErr, sheet: &str) -> PyErr {
    use pyo3::exceptions::{PyRuntimeError, PyTypeError, PyValueError};
    let ty = e.get_type(py);
    // Exact types only: a subclass may not take a message alone.
    let rebuild = [
        py.get_type::<PyValueError>(),
        py.get_type::<PyTypeError>(),
        py.get_type::<PyRuntimeError>(),
    ]
    .iter()
    .any(|t| t.is(&ty));
    let msg = crate::options::message(&e);
    if !rebuild || !(msg.starts_with("record ") || msg.starts_with("column '")) {
        return e;
    }
    let out = PyErr::from_type(ty, format!("sheet '{sheet}', {msg}"));
    out.set_cause(py, e.cause(py));
    out
}

/// Warn about each `index_columns` name that no sheet has, as
/// `column_formats` warns about its unknown names. The option is
/// workbook-wide, so a name only one sheet has is not unknown.
fn warn_unknown_index_columns(
    py: Python,
    index_columns: Option<&Vec<String>>,
    sheets: &[&[String]],
    workbook: bool,
) -> PyResult<()> {
    for name in index_columns.into_iter().flatten() {
        if sheets.iter().any(|headers| headers.contains(name)) {
            continue;
        }
        let what = if workbook {
            "no sheet has a column"
        } else {
            "unknown column"
        };
        crate::errors::warn_py(py, &format!("index_columns: {what} '{name}', skipped"))?;
    }
    Ok(())
}

/// Warn when a path target ends in `.csv` or `.tsv`: these functions write a
/// workbook whatever the extension says.
fn warn_csv_path(py: Python, function: &str, target: &Py<PyAny>) -> PyResult<()> {
    let Ok(path) = target.extract::<std::path::PathBuf>(py) else {
        return Ok(());
    };
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .map(str::to_ascii_lowercase);
    let Some(ext @ ("csv" | "tsv")) = ext.as_deref() else {
        return Ok(());
    };
    // FastExcel sets this while it writes: it picked the format itself.
    let quiet = py
        .import("rustpy_xlsxwriter")
        .and_then(|m| m.getattr("_quiet_extension"))
        .and_then(|v| v.call_method0("get"))
        .is_ok_and(|v| v.is_truthy().unwrap_or(false));
    if quiet {
        return Ok(());
    }
    crate::errors::warn_py(
        py,
        &format!(
            "{function}: '{}' ends in .{ext}, but {function} always writes an xlsx \
             workbook; use write_csv, or FastExcel, which picks the format from the \
             extension",
            path.display()
        ),
    )
}

/// Refuse a path target ending in `.xlsm` without a `vba_project`: the file
/// would be an xlsx under a macro workbook's name, which Excel refuses to
/// open. The mirror of `vba_project`'s check that its target is `.xlsm`.
fn check_xlsm(py: Python, target: &Py<PyAny>, has_vba: bool) -> PyResult<()> {
    let Ok(path) = target.extract::<std::path::PathBuf>(py) else {
        return Ok(());
    };
    if !has_vba
        && path
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("xlsm"))
    {
        return Err(crate::options::value_err(format!(
            "'{}' ends in .xlsm, a workbook with macros, but no vba_project was given; \
             pass vba_project, or save as .xlsx",
            path.display()
        )));
    }
    Ok(())
}

/// Refuse a header row past Excel's last row before anything is written; the
/// crate would only refuse it once a cell landed there, and not at all for
/// an empty sheet.
fn check_header_row(row: u32, at: &str) -> PyResult<()> {
    if row > LAST_ROW {
        return Err(crate::options::value_err(format!(
            "{at}: {row} is past Excel's last row ({LAST_ROW}, counted from 0)"
        )));
    }
    Ok(())
}

/// [`keyed_get`] plus extraction, treating an explicit `None` as absent.
/// Callers that want a Rust value rather than the raw object use this so the
/// `filter`/`map`/`transpose` dance is written once.
fn keyed_extract<'py, T>(
    dict: Option<&Bound<'py, pyo3::types::PyDict>>,
    sheet: &str,
    key: &str,
) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    keyed_get(dict, sheet)?
        .map(|v| crate::options::extract_as(&v, key, &format!("sheet '{sheet}'")))
        .transpose()
}

/// [`keyed_extract`] for a number, refusing a bool; see
/// [`crate::options::num_as`].
fn keyed_num<'py, T>(
    dict: Option<&Bound<'py, pyo3::types::PyDict>>,
    sheet: &str,
    key: &str,
) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    keyed_get(dict, sheet)?
        .map(|v| crate::options::num_as(&v, key, &format!("sheet '{sheet}'")))
        .transpose()
}

/// Resolve a per-sheet value from a dict keyed by sheet name, falling back
/// to the `"general"` key. An explicit `None` for the sheet means none.
fn keyed_get<'py>(
    dict: Option<&Bound<'py, pyo3::types::PyDict>>,
    sheet: &str,
) -> PyResult<Option<Bound<'py, PyAny>>> {
    let Some(dict) = dict else { return Ok(None) };
    let v = match dict.get_item(sheet)? {
        Some(v) => v,
        None => match dict.get_item("general")? {
            Some(v) => v,
            None => return Ok(None),
        },
    };
    Ok((!v.is_none()).then_some(v))
}

/// Warn about each key of a per-sheet option that is neither `"general"` nor
/// a sheet name, since [`keyed_get`] would ignore it without a word. Matching
/// stays exact; a key that differs from a sheet only in case says so, and a
/// key that is not a `str` (`1` for sheet `"1"`) never matches.
fn warn_unknown_sheet_keys<'a, 'py>(
    py: Python<'py>,
    sheets: &[&str],
    options: impl IntoIterator<Item = (&'a str, Vec<Bound<'py, PyAny>>)>,
) -> PyResult<()> {
    for (option, keys) in options {
        for key in keys {
            let Ok(key) = key.extract::<String>() else {
                crate::errors::warn_py(
                    py,
                    &format!(
                        "write_worksheets: {option} has a key that is not a str: {}; \
                         sheet keys are sheet names, so it is ignored.",
                        key.repr()?
                    ),
                )?;
                continue;
            };
            if key == "general" || sheets.contains(&key.as_str()) {
                continue;
            }
            let hint = sheets
                .iter()
                .find(|s| s.to_lowercase() == key.to_lowercase())
                .map(|s| format!(" (sheet keys match case exactly; did you mean '{s}'?)"))
                .unwrap_or_default();
            crate::errors::warn_py(
                py,
                &format!(
                    "write_worksheets: {option} names no sheet: '{key}'{hint}; it is ignored."
                ),
            )?;
        }
    }
    Ok(())
}

/// Why `name` is not a valid Excel sheet name, or `None` when it is. Excel
/// counts the 31 in UTF-16 units, so an emoji takes two.
fn sheet_name_error(name: &str) -> Option<&'static str> {
    if name.is_empty() {
        Some("cannot be empty")
    } else if name.encode_utf16().count() > 31 {
        Some("must be at most 31 characters (an emoji counts as two)")
    } else if name.contains(['[', ']', ':', '*', '?', '/', '\\']) {
        Some("cannot contain [ ] : * ? / \\")
    } else if name.contains('\0') {
        Some("cannot contain a NUL character")
    } else if name.starts_with('\'') || name.ends_with('\'') {
        Some("cannot start or end with an apostrophe")
    } else {
        None
    }
}

// Not a `///` doc comment: pyo3 turns those into `__doc__`, which then
// shadows the richer stub entry in `rustpy_xlsxwriter.pyi` — the one
// mypy, IDEs and the docs site all read. Keep the prose in one place.
#[pyfunction]
pub fn validate_sheet_name(name: &str) -> bool {
    sheet_name_error(name).is_none()
}

/// Validate a sheet name or return a `PyValueError` with a consistent message.
fn ensure_valid_sheet_name(name: &str) -> PyResult<()> {
    match sheet_name_error(name) {
        None => Ok(()),
        Some(reason) => Err(crate::options::value_err(format!(
            "Invalid sheet name '{}': a sheet name {reason}",
            name.replace('\0', "\\0")
        ))),
    }
}

/// Refuse a sheet name already taken, ignoring case as Excel does. The
/// crate only finds it at save and names it lowercased, so the caller would
/// see a name they never wrote.
fn claim_sheet_name(taken: &mut HashMap<String, String>, name: &str) -> PyResult<()> {
    match taken.get(&name.to_lowercase()) {
        None => {
            taken.insert(name.to_lowercase(), name.to_string());
            Ok(())
        }
        Some(first) => {
            let first = if first == name {
                String::new()
            } else {
                format!(" (as '{first}'; Excel compares sheet names ignoring case)")
            };
            Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
                "Excel write error: sheet name '{name}' has already been used{first}"
            )))
        }
    }
}

/// Refuse a table name used twice in the workbook, or also given as a
/// defined name: Excel keeps one namespace for both, ignoring case, and the
/// crate would only fail at save with a message naming neither.
fn check_table_names<'py>(
    tables: impl Iterator<Item = (String, Option<Bound<'py, PyAny>>)>,
    defined_names: Option<&Bound<'py, pyo3::types::PyDict>>,
) -> PyResult<()> {
    // Lower-cased name -> (sheet, name as given).
    let mut seen: HashMap<String, (String, String)> = HashMap::new();
    for (sheet, spec) in tables {
        let Some(spec) = spec else { continue };
        let Ok(spec) = spec.cast::<pyo3::types::PyDict>() else {
            continue;
        };
        let Some(name) = spec.get_item("name")? else {
            continue;
        };
        let Ok(name) = name.extract::<String>() else {
            continue;
        };
        if let Some((first, _)) = seen.insert(name.to_lowercase(), (sheet.clone(), name.clone())) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "table: the name '{name}' is used on sheets '{first}' and '{sheet}'; a table \
                 name must be unique in the workbook, ignoring case"
            )));
        }
    }
    let Some(defined) = defined_names else {
        return Ok(());
    };
    for key in defined.keys() {
        let Ok(key) = key.extract::<String>() else {
            continue;
        };
        // A sheet-scoped name ("Sheet!x") still clashes with a table name.
        let bare = key.rsplit_once('!').map_or(key.as_str(), |(_, n)| n);
        if let Some((sheet, name)) = seen.get(&bare.to_lowercase()) {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "table: the name '{name}' on sheet '{sheet}' is also a defined name \
                 ('{key}'); Excel keeps one namespace for both"
            )));
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
#[pyfunction]
#[pyo3(signature = (records_with_sheet_name, file_name, password = None, freeze_panes = None, float_format = None, datetime_format = None, index_columns = None, autofit = false, bold_headers = false, column_width = None, column_widths = None, column_formats = None, header_format = None, dedupe_strings = None, header_row = None, merge_ranges = None, row_heights = None, row_formats = None, banded_rows = None, autofilter = None, url_columns = None, totals_row = None, totals_label = None, totals_format = None, formula_columns = None, na_rep = None, inf_value = None, page_setup = None, conditional_formats = None, sheet_view = None, ignore_errors = None, data_validations = None, outline = None, notes = None, note_columns = None, cells = None, images = None, textboxes = None, buttons = None, sparklines = None, charts = None, columns = None, compression_level = None, properties = None, protection = None, defined_names = None, table = None, chartsheets = None, vba_project = None))]
pub fn write_worksheets(
    py: Python,
    records_with_sheet_name: Vec<(String, WorksheetData)>,
    file_name: Py<PyAny>,
    password: Option<String>,
    freeze_panes: Option<FreezePanesConfig>,
    float_format: Option<String>,
    datetime_format: Option<String>,
    index_columns: Option<Bound<'_, PyAny>>,
    autofit: bool,
    bold_headers: bool,
    column_width: Option<Bound<'_, pyo3::types::PyDict>>,
    column_widths: Option<Bound<'_, pyo3::types::PyDict>>,
    column_formats: Option<Bound<'_, pyo3::types::PyDict>>,
    header_format: Option<Bound<'_, pyo3::types::PyDict>>,
    dedupe_strings: Option<Bound<'_, pyo3::types::PyDict>>,
    header_row: Option<Bound<'_, pyo3::types::PyDict>>,
    merge_ranges: Option<Bound<'_, pyo3::types::PyDict>>,
    row_heights: Option<Bound<'_, pyo3::types::PyDict>>,
    row_formats: Option<Bound<'_, pyo3::types::PyDict>>,
    banded_rows: Option<Bound<'_, pyo3::types::PyDict>>,
    autofilter: Option<Bound<'_, pyo3::types::PyDict>>,
    url_columns: Option<Bound<'_, pyo3::types::PyDict>>,
    totals_row: Option<Bound<'_, pyo3::types::PyDict>>,
    totals_label: Option<Bound<'_, pyo3::types::PyDict>>,
    totals_format: Option<Bound<'_, pyo3::types::PyDict>>,
    formula_columns: Option<Bound<'_, pyo3::types::PyDict>>,
    na_rep: Option<String>,
    inf_value: Option<String>,
    page_setup: Option<Bound<'_, pyo3::types::PyDict>>,
    conditional_formats: Option<Bound<'_, pyo3::types::PyDict>>,
    sheet_view: Option<Bound<'_, pyo3::types::PyDict>>,
    ignore_errors: Option<Bound<'_, pyo3::types::PyDict>>,
    data_validations: Option<Bound<'_, pyo3::types::PyDict>>,
    outline: Option<Bound<'_, pyo3::types::PyDict>>,
    notes: Option<Bound<'_, pyo3::types::PyDict>>,
    note_columns: Option<Bound<'_, pyo3::types::PyDict>>,
    cells: Option<Bound<'_, pyo3::types::PyDict>>,
    images: Option<Bound<'_, pyo3::types::PyDict>>,
    textboxes: Option<Bound<'_, pyo3::types::PyDict>>,
    buttons: Option<Bound<'_, pyo3::types::PyDict>>,
    sparklines: Option<Bound<'_, pyo3::types::PyDict>>,
    charts: Option<Bound<'_, pyo3::types::PyDict>>,
    columns: Option<Bound<'_, pyo3::types::PyDict>>,
    compression_level: Option<Bound<'_, PyAny>>,
    properties: Option<Bound<'_, pyo3::types::PyDict>>,
    protection: Option<Bound<'_, pyo3::types::PyDict>>,
    defined_names: Option<Bound<'_, pyo3::types::PyDict>>,
    table: Option<Bound<'_, pyo3::types::PyDict>>,
    chartsheets: Option<Bound<'_, PyAny>>,
    vba_project: Option<std::path::PathBuf>,
) -> PyResult<()> {
    let index_columns = column_names(index_columns, "index_columns")?;
    NumReps {
        na: na_rep.as_deref(),
        inf: inf_value.as_deref(),
    }
    .check()?;
    warn_csv_path(py, "write_worksheets", &file_name)?;
    check_xlsm(py, &file_name, vba_project.is_some())?;
    let mut workbook = crate::workbook_io::new_workbook();
    crate::buttons::warn_without_vba(
        py,
        buttons.as_ref().map(|b| b.as_any()),
        vba_project.is_some(),
    )?;
    crate::workbook_extras::apply_vba_project(py, &mut workbook, vba_project, &file_name)?;
    crate::workbook_io::apply_compression_level(&mut workbook, compression_level.as_ref())?;
    crate::workbook_extras::apply_properties(&mut workbook, properties.as_ref())?;
    let protection = crate::workbook_extras::parse_protection(protection.as_ref())?;
    let mut chartsheets = crate::charts::parse_chartsheets(chartsheets.as_ref())?;
    // Every name up front, so a bad one late in the list costs no sheet's
    // work, and a reused one is found before anything is written.
    let mut taken = HashMap::new();
    let names = records_with_sheet_name.iter().map(|(n, _)| n);
    for name in names.chain(chartsheets.iter().map(|c| &c.name)) {
        ensure_valid_sheet_name(name)?;
        claim_sheet_name(&mut taken, name)?;
    }
    let tables = records_with_sheet_name
        .iter()
        .map(|(n, _)| Ok((n.clone(), keyed_get(table.as_ref(), n)?)))
        .collect::<PyResult<Vec<_>>>()?;
    check_table_names(tables.into_iter(), defined_names.as_ref())?;
    // Each data sheet's headers, header row and row count, for the charts.
    let mut written: HashMap<String, (Vec<String>, u32, u32)> = HashMap::new();
    let mut hidden = Vec::new();
    let mut selected = Vec::new();
    {
        let sheets: Vec<&str> = records_with_sheet_name
            .iter()
            .map(|(n, _)| n.as_str())
            .collect();
        fn keys<'py>(d: &Option<Bound<'py, pyo3::types::PyDict>>) -> Vec<Bound<'py, PyAny>> {
            d.iter().flat_map(|d| d.keys()).collect()
        }
        let freeze_keys = freeze_panes
            .iter()
            .flat_map(|c| c.per_sheet.keys())
            .map(|k| pyo3::types::PyString::new(py, k).into_any())
            .collect();
        warn_unknown_sheet_keys(
            py,
            &sheets,
            [
                ("freeze_panes", freeze_keys),
                ("column_width", keys(&column_width)),
                ("column_widths", keys(&column_widths)),
                ("column_formats", keys(&column_formats)),
                ("header_format", keys(&header_format)),
                ("dedupe_strings", keys(&dedupe_strings)),
                ("header_row", keys(&header_row)),
                ("merge_ranges", keys(&merge_ranges)),
                ("row_heights", keys(&row_heights)),
                ("row_formats", keys(&row_formats)),
                ("banded_rows", keys(&banded_rows)),
                ("autofilter", keys(&autofilter)),
                ("url_columns", keys(&url_columns)),
                ("totals_row", keys(&totals_row)),
                ("totals_label", keys(&totals_label)),
                ("totals_format", keys(&totals_format)),
                ("formula_columns", keys(&formula_columns)),
                ("page_setup", keys(&page_setup)),
                ("conditional_formats", keys(&conditional_formats)),
                ("sheet_view", keys(&sheet_view)),
                ("ignore_errors", keys(&ignore_errors)),
                ("data_validations", keys(&data_validations)),
                ("outline", keys(&outline)),
                ("notes", keys(&notes)),
                ("note_columns", keys(&note_columns)),
                ("cells", keys(&cells)),
                ("images", keys(&images)),
                ("textboxes", keys(&textboxes)),
                ("buttons", keys(&buttons)),
                ("sparklines", keys(&sparklines)),
                ("charts", keys(&charts)),
                ("columns", keys(&columns)),
                ("table", keys(&table)),
            ],
        )?;
    }
    for (sheet_name, records) in records_with_sheet_name {
        let dedupe = keyed_extract::<bool>(dedupe_strings.as_ref(), &sheet_name, "dedupe_strings")?
            .unwrap_or(false);

        let sheet_header_row =
            keyed_num::<u32>(header_row.as_ref(), &sheet_name, "header_row")?.unwrap_or(0);
        check_header_row(sheet_header_row, &format!("header_row['{sheet_name}']"))?;
        let sheet_band = keyed_extract::<String>(banded_rows.as_ref(), &sheet_name, "banded_rows")?;
        let layout = crate::layout::resolve_layout(
            sheet_header_row,
            keyed_get(merge_ranges.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(row_heights.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(row_formats.as_ref(), &sheet_name)?.as_ref(),
            sheet_band,
            keyed_get(autofilter.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(totals_row.as_ref(), &sheet_name)?.as_ref(),
            keyed_extract::<String>(totals_label.as_ref(), &sheet_name, "totals_label")?,
            keyed_extract::<crate::format::Format>(
                totals_format.as_ref(),
                &sheet_name,
                "totals_format",
            )?
            .map(|f| f.inner),
            // Workbook-wide, like float_format: cloned per sheet because the
            // layout owns its strings.
            na_rep.clone(),
            inf_value.clone(),
            keyed_get(page_setup.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(conditional_formats.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(sheet_view.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(ignore_errors.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(data_validations.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(outline.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(notes.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(note_columns.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(cells.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(images.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(textboxes.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(buttons.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(sparklines.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(charts.as_ref(), &sheet_name)?.as_ref(),
            keyed_get(table.as_ref(), &sheet_name)?.as_ref(),
        )?;

        // Tables and filter criteria need the buffered writer; see
        // `SheetLayout::needs_buffered_rows`. So does autofit: in
        // constant-memory mode the crate sizes columns from the last row only.
        // ponytail: autofit buffers the whole sheet; track per-column widths
        // in the cell writers if memory on huge autofit sheets matters.
        let buffered = dedupe || autofit || layout.needs_buffered_rows();
        let worksheet = if buffered {
            workbook.add_worksheet()
        } else {
            workbook
                .add_worksheet_with_constant_memory()
                .map_err(xlsx_err)?
        };
        worksheet.set_name(&sheet_name).map_err(xlsx_err)?;

        let pane = freeze_panes
            .as_ref()
            .map(|c| c.resolve(&sheet_name))
            .unwrap_or_default();

        let sheet_uniform = keyed_num::<f64>(column_width.as_ref(), &sheet_name, "column_width")?;
        let sheet_spec: Option<Bound<'_, PyAny>> = keyed_get(column_widths.as_ref(), &sheet_name)?;

        let sheet_col_fmts: Option<Bound<'_, PyAny>> =
            keyed_get(column_formats.as_ref(), &sheet_name)?;
        let sheet_hdr_fmt = keyed_extract::<crate::format::Format>(
            header_format.as_ref(),
            &sheet_name,
            "header_format",
        )?;

        let sheet_urls = keyed_get(url_columns.as_ref(), &sheet_name)?;

        let sheet_columns = match keyed_get(columns.as_ref(), &sheet_name)? {
            Some(v) if v.is_instance_of::<PyString>() => {
                column_names(Some(v), &format!("columns on sheet '{sheet_name}'"))?
            }
            Some(v) => Some(crate::options::extract_as::<Vec<String>>(
                &v,
                "columns",
                &format!("sheet '{sheet_name}'"),
            )?),
            None => None,
        };
        if sheet_columns.as_ref().is_some_and(Vec::is_empty) {
            return Err(crate::options::value_err(format!(
                "columns on sheet '{sheet_name}': the list is empty, so there is nothing to write"
            )));
        }
        let (headers, rows) = write_worksheet_content(
            worksheet,
            &records,
            password.as_ref(),
            pane.row,
            pane.col,
            float_format.as_ref(),
            datetime_format.as_ref(),
            index_columns.as_ref(),
            autofit,
            bold_headers,
            sheet_uniform,
            sheet_spec.as_ref(),
            sheet_col_fmts.as_ref(),
            sheet_hdr_fmt.as_ref(),
            &layout,
            sheet_urls.as_ref(),
            keyed_get(formula_columns.as_ref(), &sheet_name)?.as_ref(),
            sheet_columns.as_ref(),
            buffered,
            py,
        )
        .map_err(|e| in_sheet(py, e, &sheet_name))?;
        crate::workbook_extras::apply_protection(worksheet, protection.as_ref());
        if layout.view.is_selected() {
            selected.push(sheet_name.clone());
        }
        if layout.view.is_hidden() {
            hidden.push(sheet_name.clone());
        }
        written.insert(sheet_name, (headers, layout.header_row, rows));
    }

    let all_headers: Vec<&[String]> = written.values().map(|(h, _, _)| h.as_slice()).collect();
    warn_unknown_index_columns(py, index_columns.as_ref(), &all_headers, true)?;

    // In position order, so each insert lands where it was asked to.
    chartsheets.sort_by_key(|c| c.position.unwrap_or(usize::MAX));
    for sheet in &chartsheets {
        let (headers, header_row, data_rows) = written.get(&sheet.source).ok_or_else(|| {
            crate::options::value_err(format!(
                "chartsheet '{}': no data sheet named '{}'",
                sheet.name, sheet.source
            ))
        })?;
        let chart = sheet.chart(&crate::charts::Source {
            sheet: &sheet.source,
            headers,
            header_row: *header_row,
            data_rows: *data_rows,
        })?;
        let chartsheet = workbook
            .add_chartsheet()
            .set_name(&sheet.name)
            .map_err(xlsx_err)?
            .insert_chart(0, 0, &chart)
            .map_err(xlsx_err)?;
        // Every sheet is locked, this one too. A chartsheet reads only
        // `contents` and `edit_objects`, and the crate takes the second as
        // "lock the chart", the reverse of a worksheet, so it is flipped:
        // left out, the chart is locked, as Excel does.
        if let Some(password) = password.as_deref() {
            chartsheet.protect_with_password(password);
        }
        if let Some(options) = protection.as_ref() {
            let mut options = options.clone();
            options.edit_objects = !options.edit_objects;
            chartsheet.protect_with_options(&options);
        }
        if let Some(position) = sheet.position {
            let sheets = workbook.worksheets_mut();
            let added = sheets.pop().expect("just added");
            sheets.insert(position.min(sheets.len()), added);
        }
    }

    crate::sheet_view::activate_first_visible(&mut workbook, &hidden, &selected)?;
    crate::workbook_extras::apply_defined_names(&mut workbook, defined_names.as_ref())?;
    save_workbook(py, &mut workbook, file_name)?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
#[pyfunction]
#[pyo3(signature = (records, file_name, sheet_name = None, password = None, freeze_row = None, freeze_col = None, float_format = None, datetime_format = None, index_columns = None, autofit = false, bold_headers = false, column_width = None, column_widths = None, column_formats = None, header_format = None, dedupe_strings = false, header_row = None, merge_ranges = None, row_heights = None, row_formats = None, banded_rows = None, autofilter = None, url_columns = None, totals_row = None, totals_label = None, totals_format = None, formula_columns = None, na_rep = None, inf_value = None, page_setup = None, conditional_formats = None, sheet_view = None, ignore_errors = None, data_validations = None, outline = None, notes = None, note_columns = None, cells = None, images = None, textboxes = None, buttons = None, sparklines = None, charts = None, columns = None, compression_level = None, properties = None, protection = None, defined_names = None, table = None, vba_project = None))]
pub fn write_worksheet(
    py: Python,
    records: WorksheetData,
    file_name: Py<PyAny>,
    sheet_name: Option<String>,
    password: Option<String>,
    freeze_row: Option<Bound<'_, PyAny>>,
    freeze_col: Option<Bound<'_, PyAny>>,
    float_format: Option<String>,
    datetime_format: Option<String>,
    index_columns: Option<Bound<'_, PyAny>>,
    autofit: bool,
    bold_headers: bool,
    column_width: Option<Bound<'_, PyAny>>,
    column_widths: Option<Bound<'_, PyAny>>,
    column_formats: Option<Bound<'_, PyAny>>,
    header_format: Option<Bound<'_, crate::format::Format>>,
    dedupe_strings: bool,
    header_row: Option<Bound<'_, PyAny>>,
    merge_ranges: Option<Bound<'_, PyAny>>,
    row_heights: Option<Bound<'_, PyAny>>,
    row_formats: Option<Bound<'_, PyAny>>,
    banded_rows: Option<String>,
    autofilter: Option<Bound<'_, PyAny>>,
    url_columns: Option<Bound<'_, PyAny>>,
    totals_row: Option<Bound<'_, PyAny>>,
    totals_label: Option<String>,
    totals_format: Option<Bound<'_, crate::format::Format>>,
    formula_columns: Option<Bound<'_, PyAny>>,
    na_rep: Option<String>,
    inf_value: Option<String>,
    page_setup: Option<Bound<'_, PyAny>>,
    conditional_formats: Option<Bound<'_, PyAny>>,
    sheet_view: Option<Bound<'_, PyAny>>,
    ignore_errors: Option<Bound<'_, PyAny>>,
    data_validations: Option<Bound<'_, PyAny>>,
    outline: Option<Bound<'_, PyAny>>,
    notes: Option<Bound<'_, PyAny>>,
    note_columns: Option<Bound<'_, PyAny>>,
    cells: Option<Bound<'_, PyAny>>,
    images: Option<Bound<'_, PyAny>>,
    textboxes: Option<Bound<'_, PyAny>>,
    buttons: Option<Bound<'_, PyAny>>,
    sparklines: Option<Bound<'_, PyAny>>,
    charts: Option<Bound<'_, PyAny>>,
    columns: Option<Bound<'_, PyAny>>,
    compression_level: Option<Bound<'_, PyAny>>,
    properties: Option<Bound<'_, pyo3::types::PyDict>>,
    protection: Option<Bound<'_, pyo3::types::PyDict>>,
    defined_names: Option<Bound<'_, pyo3::types::PyDict>>,
    table: Option<Bound<'_, PyAny>>,
    vba_project: Option<std::path::PathBuf>,
) -> PyResult<()> {
    let index_columns = column_names(index_columns, "index_columns")?;
    let columns = column_names(columns, "columns")?;
    // Wider than the cell types, so a negative value is a ValueError that
    // names the argument, as `freeze_panes` gives, not a bare OverflowError.
    let freeze_row: Option<u32> = freeze_row
        .map(|v| crate::options::num_as(&v, "freeze_row", "write_worksheet"))
        .transpose()?;
    let freeze_col: Option<u16> = freeze_col
        .map(|v| crate::options::num_as(&v, "freeze_col", "write_worksheet"))
        .transpose()?;
    let column_width: Option<f64> = column_width
        .map(|v| crate::options::num_as(&v, "column_width", "write_worksheet"))
        .transpose()?;
    let header_row: u32 = header_row
        .filter(|v| !v.is_none())
        .map(|v| crate::options::num_as(&v, "header_row", "write_worksheet"))
        .transpose()?
        .unwrap_or(0);
    check_header_row(header_row, "header_row")?;
    NumReps {
        na: na_rep.as_deref(),
        inf: inf_value.as_deref(),
    }
    .check()?;
    let layout = crate::layout::resolve_layout(
        header_row,
        merge_ranges.as_ref(),
        row_heights.as_ref(),
        row_formats.as_ref(),
        banded_rows,
        autofilter.as_ref(),
        totals_row.as_ref(),
        totals_label,
        totals_format.map(|f| f.borrow().inner.clone()),
        na_rep,
        inf_value,
        page_setup.as_ref(),
        conditional_formats.as_ref(),
        sheet_view.as_ref(),
        ignore_errors.as_ref(),
        data_validations.as_ref(),
        outline.as_ref(),
        notes.as_ref(),
        note_columns.as_ref(),
        cells.as_ref(),
        images.as_ref(),
        textboxes.as_ref(),
        buttons.as_ref(),
        sparklines.as_ref(),
        charts.as_ref(),
        table.as_ref(),
    )?;
    if columns.as_ref().is_some_and(Vec::is_empty) {
        return Err(crate::options::value_err(
            "columns: the list is empty, so there is nothing to write".into(),
        ));
    }
    warn_csv_path(py, "write_worksheet", &file_name)?;
    check_xlsm(py, &file_name, vba_project.is_some())?;
    check_table_names(
        std::iter::once((
            sheet_name.clone().unwrap_or_else(|| "Sheet1".into()),
            table.clone(),
        )),
        defined_names.as_ref(),
    )?;
    let mut workbook = crate::workbook_io::new_workbook();
    crate::buttons::warn_without_vba(py, buttons.as_ref(), vba_project.is_some())?;
    crate::workbook_extras::apply_vba_project(py, &mut workbook, vba_project, &file_name)?;
    crate::workbook_io::apply_compression_level(&mut workbook, compression_level.as_ref())?;
    crate::workbook_extras::apply_properties(&mut workbook, properties.as_ref())?;
    let protection = crate::workbook_extras::parse_protection(protection.as_ref())?;
    // Tables, filter criteria and autofit need the buffered writer; see the
    // multi-sheet writer above.
    let buffered = dedupe_strings || autofit || layout.needs_buffered_rows();
    let worksheet = if buffered {
        workbook.add_worksheet()
    } else {
        workbook
            .add_worksheet_with_constant_memory()
            .map_err(xlsx_err)?
    };

    if let Some(sheet_name) = sheet_name {
        ensure_valid_sheet_name(&sheet_name)?;
        worksheet.set_name(sheet_name).map_err(xlsx_err)?;
    }

    let hdr_borrow = header_format.as_ref().map(|h| h.borrow());
    let hdr_ref = hdr_borrow.as_deref();

    let (headers, _) = write_worksheet_content(
        worksheet,
        &records,
        password.as_ref(),
        freeze_row,
        freeze_col,
        float_format.as_ref(),
        datetime_format.as_ref(),
        index_columns.as_ref(),
        autofit,
        bold_headers,
        column_width,
        column_widths.as_ref(),
        column_formats.as_ref(),
        hdr_ref,
        &layout,
        url_columns.as_ref(),
        formula_columns.as_ref(),
        columns.as_ref(),
        buffered,
        py,
    )?;
    warn_unknown_index_columns(py, index_columns.as_ref(), &[&headers], false)?;
    crate::workbook_extras::apply_protection(worksheet, protection.as_ref());
    let hidden: Vec<_> = layout
        .view
        .is_hidden()
        .then(|| worksheet.name())
        .into_iter()
        .collect();
    crate::sheet_view::activate_first_visible(&mut workbook, &hidden, &[])?;

    crate::workbook_extras::apply_defined_names(&mut workbook, defined_names.as_ref())?;
    save_workbook(py, &mut workbook, file_name)?;
    Ok(())
}
