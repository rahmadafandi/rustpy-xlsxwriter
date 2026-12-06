use pyo3::prelude::*;
use pyo3::types::{PyBool, PyDate, PyDateTime, PyFloat, PyInt, PyString, PyTime};
use pyo3::{Py, PyAny, Python};
use rust_xlsxwriter::{Format, XlsxError};
use std::collections::HashMap;

use crate::cell::{classify_and_write, try_cached, CellWriter};
use crate::data_types::{FreezePanesConfig, WorksheetData};
use crate::helpers::{
    py_calendar_err, py_date_to_excel, py_datetime_to_excel, py_time_to_excel, save_workbook,
    string_err, write_all_headers, write_bool_opt, write_datetime_opt, write_num, write_string_opt,
    write_url_or_text, ColType, Loc,
};
use crate::utils::ensure_valid_sheet_name;

/// Map a crate error to the Python exception that matches its cause.
///
/// `IoError` and `TempFileError` are filesystem problems, so `OSError`.
/// `NameReused` is a table or defined name the caller gave twice, so
/// `ValueError`; it only surfaces at save, when every name is known. So is a
/// string, merge, sparkline, outline level or cell position past what Excel
/// allows. Anything else Excel refuses is a `RuntimeError`.
pub fn xlsx_err(e: XlsxError) -> PyErr {
    let mut message = format!("Excel write error: {e}");
    // An unnamed table is named Table1, Table2, ... in workbook order, which
    // a name the caller gave can clash with without being given twice.
    if let XlsxError::NameReused(name) = &e {
        // The crate compares names ignoring case.
        let auto = name.len() > 5
            && name.is_char_boundary(5)
            && name[..5].eq_ignore_ascii_case("table")
            && name[5..].bytes().all(|b| b.is_ascii_digit());
        if auto {
            message.push_str(
                " A table without a 'name' is named Table1, Table2, ... in workbook \
                 order, so this may be such an automatic name; give the tables names \
                 that differ from it.",
            );
        }
    }
    match e {
        XlsxError::IoError(ref io) => crate::atomic_file::os_err(io, message),
        XlsxError::TempFileError(..) => PyErr::new::<pyo3::exceptions::PyIOError, _>(message),
        // Each of these is an option value the crate refused: a chart, rule
        // or validation setting, a link, an image's bytes, or a parameter
        // such as a defined name's sheet scope, which only surfaces at save.
        XlsxError::NameReused(_)
        | XlsxError::ChartError(_)
        | XlsxError::ConditionalFormatError(_)
        | XlsxError::DataValidationError(_)
        | XlsxError::UnknownUrlType(_)
        | XlsxError::UnknownImageType
        | XlsxError::ImageDimensionError
        | XlsxError::ParameterError(_)
        // A cell, merge, sparkline or outline level the caller asked for
        // that Excel cannot hold.
        | XlsxError::MaxStringLengthExceeded
        | XlsxError::MergeRangeSingleCell
        | XlsxError::MergeRangeOverlaps(..)
        | XlsxError::SparklineError(_)
        | XlsxError::RowColumnLimitError
        | XlsxError::MaxGroupLevelExceeded => crate::options::value_err(message),
        _ => PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(message),
    }
}

/// Excel's last row and column, 0-based.
const LAST_ROW: u32 = 1_048_575;
const LAST_COL: usize = 16_383;

/// The error for a data row past Excel's last row, naming the sheet and the
/// record. The crate's own error says only that some row or column is out of
/// range, which leaves a multi-sheet caller guessing.
fn row_limit_err(worksheet: &rust_xlsxwriter::Worksheet, row: u32, first_data_row: u32) -> PyErr {
    // Counted from 0, as every other error naming a record is: it is the
    // record's index in the list.
    let record = row.saturating_sub(first_data_row);
    PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
        "Excel write error: sheet '{}': record {record} would go on row {}, past Excel's \
         last row ({}). This sheet has room for {} records below its header; split the \
         data across sheets.",
        worksheet.name(),
        row as u64 + 1,
        LAST_ROW as u64 + 1,
        (LAST_ROW + 1).saturating_sub(first_data_row),
    ))
}

/// Refuse more columns than Excel has, naming the sheet.
fn check_column_count(worksheet: &rust_xlsxwriter::Worksheet, headers: &[String]) -> PyResult<()> {
    if headers.len() > LAST_COL + 1 {
        return Err(PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
            "Excel write error: sheet '{}' has {} columns, past Excel's limit of {}.",
            worksheet.name(),
            headers.len(),
            LAST_COL + 1,
        )));
    }
    Ok(())
}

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

/// The error for an aware timestamp column that could not be converted to
/// its local wall clock: an Arrow stream that is not a polars or pandas
/// DataFrame. Writing its UTC time would show a different hour than the
/// data does.
fn aware_column_err(aware: &[(String, String)]) -> PyErr {
    let (name, zone) = &aware[0];
    crate::options::value_err(format!(
        "column '{name}' is timezone-aware ({zone}). Excel has no timezone, so an aware \
         datetime is written as its local wall clock; a polars or pandas DataFrame is \
         converted automatically, but this Arrow stream cannot be. Drop the zone first, \
         keeping the local time (for a pyarrow table, pyarrow.compute.local_timestamp), \
         or pass a DataFrame."
    ))
}

/// [`CellWriter`] sink that writes one Python scalar to an Excel cell.
///
/// `col_override` is an explicit per-column `Format` (from `column_formats`).
/// When `Some`, it wins over `float_fmt` for numeric cells and over
/// `datetime_fmt` for datetime cells. The detection order lives in
/// [`crate::cell`]; this only encodes the per-type Excel action.
struct ExcelCell<'a> {
    worksheet: &'a mut rust_xlsxwriter::Worksheet,
    row: u32,
    col: u16,
    /// Format for cells that otherwise carry none (strings, bools, blanks).
    /// Only set on banded rows.
    text_fmt: Option<&'a Format>,
    float_fmt: Option<&'a Format>,
    datetime_fmt: &'a Format,
    /// Format for time-of-day cells, attached to each one: a column of times
    /// gets no column format, so there is nothing for the cell to inherit.
    time_fmt: &'a Format,
    col_override: Option<&'a Format>,
    /// What each column has held so far; see [`DateCol`].
    date_cols: &'a mut [DateCol],
    /// When banding is on, datetimes are formatted per cell instead of via a
    /// one-shot column format — a column format is fixed for every row and so
    /// cannot alternate.
    per_cell_datetime: bool,
    /// Text for NaN and the infinities; see [`crate::helpers::NumReps`].
    reps: crate::helpers::NumReps<'a>,
    /// This column was listed in `url_columns`, so strings become links.
    is_url: bool,
    /// The sheet's headers, and the record index on the records path, for an
    /// error that has to say where a value came from. Both are set once per
    /// row, so naming the source costs nothing until something fails.
    headers: &'a [String],
    record: Option<usize>,
    /// Display text for the link, when `url_columns` named a text column.
    /// Owned: it comes from another cell of the same row, whose Python object
    /// does not outlive the lookup. One allocation per link cell, and link
    /// columns are few.
    url_text: Option<String>,
    big_ints: &'a crate::helpers::BigInts,
    unfilterable: &'a crate::filter::Unfilterable,
    /// The row has a `row_formats` entry, merged into the formats above. A
    /// datetime is then formatted on the cell, so the merged format never
    /// becomes the column's.
    row_fmt: Option<&'a Format>,
    /// The column format a datetime column gets: the plain (unbanded) row's,
    /// so a cell that inherits it, a totals cell say, shows a date even when
    /// the data rows carry their formats themselves.
    column_datetime: &'a Format,
    /// General for a number after the column's datetimes; see [`DateCol`].
    /// Merged with the row's format on a `row_formats` row.
    general: &'a Format,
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
enum DateCol {
    #[default]
    Fresh,
    Numbers,
    Dates,
}

/// Which of `headers` are `index_columns`, paired with the bold format their
/// cells take; `None` when there are none.
fn index_mask<'f>(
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
        if *state == DateCol::Fresh {
            *state = DateCol::Dates;
            self.worksheet
                .set_column_format(self.col, self.column_datetime)
                .map_err(xlsx_err)?;
        }
        if self.per_cell_datetime || self.row_fmt.is_some() || *state == DateCol::Numbers {
            self.worksheet
                .write_datetime_with_format(self.row, self.col, excel_dt, fmt)
                .map_err(xlsx_err)?;
            return Ok(());
        }
        self.worksheet
            .write_datetime(self.row, self.col, excel_dt)
            .map_err(xlsx_err)?;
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
        write_string_opt(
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

    fn write_none(&mut self) -> PyResult<()> {
        self.put_string(self.reps.na_text())
    }

    fn write_str(&mut self, s: &str) -> PyResult<()> {
        self.put_string(s)
    }

    fn write_bool(&mut self, b: bool) -> PyResult<()> {
        self.unfilterable.mark(self.col);
        write_bool_opt(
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

/// Per-column scalar classification shared by the Pandas and Polars writers.
/// Resolved once per column (outside the row loop) to skip per-cell dtype
/// probing.
#[derive(Copy, Clone, PartialEq, Eq)]
enum ScalarKind {
    Int,
    Float,
    Bool,
    Temporal,
    Other,
}

/// Classify a Polars dtype from its stringified form. Cheaper than three
/// `call_method0("is_*")` Python round-trips per column.
fn polars_kind(dtype_str: &str) -> ScalarKind {
    if dtype_str.starts_with("Int") || dtype_str.starts_with("UInt") {
        ScalarKind::Int
    } else if dtype_str.starts_with("Float") || dtype_str == "Decimal" {
        ScalarKind::Float
    } else if dtype_str == "Boolean" {
        ScalarKind::Bool
    } else if dtype_str.starts_with("Date")
        || dtype_str.starts_with("Datetime")
        || dtype_str.starts_with("Time")
        || dtype_str.starts_with("Duration")
    {
        ScalarKind::Temporal
    } else {
        ScalarKind::Other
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
                        crate::helpers::calendar_err,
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
                    final_headers = crate::helpers::apply_selection(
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
                        crate::format::resolve_column_formats(column_formats, &final_headers, py)?;
                    let (plain, banded) = crate::format::build_palettes(
                        &col_formats,
                        float_fmt.as_ref(),
                        &datetime_fmt,
                        layout.band_color.as_deref(),
                        index_mask(index_columns, &final_headers, &bold_fmt),
                    )?;
                    let url_cols =
                        crate::helpers::resolve_url_columns(url_columns, &final_headers, py)?;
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
                if started {
                    return Err(stream_err);
                }
                let df = stream_obj.bind(py);
                let polars = crate::utils::is_polars_frame(df)?;
                if !df.hasattr("columns")? || !df.hasattr("dtypes")? {
                    return Err(stream_err);
                }
                if polars {
                    write_dataframe(
                        worksheet,
                        py,
                        stream_obj,
                        &mut final_headers,
                        &mut data_rows,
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
                        true,
                        "to_list",
                        |dtype| Ok(polars_kind(&dtype.to_string())),
                    )?;
                } else {
                    write_dataframe(
                        worksheet,
                        py,
                        stream_obj,
                        &mut final_headers,
                        &mut data_rows,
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
                        false,
                        "tolist",
                        |dtype| {
                            let kind: String = dtype.getattr("kind")?.extract()?;
                            Ok(map_pandas_kind(kind.chars().next().unwrap_or('O')))
                        },
                    )?;
                }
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
            let mut url_cols: Vec<crate::helpers::UrlCol> = Vec::new();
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

            for (row_idx, row_res) in rows.enumerate() {
                let row_obj = row_res?;
                let row_dict = row_obj.cast::<pyo3::types::PyDict>().map_err(|_| {
                    PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                        "Items in records must be dictionaries",
                    )
                })?;

                if !headers_written {
                    let mut keys: Vec<String> = Vec::new();
                    for key in row_dict.keys().iter() {
                        let key = key.cast_into::<PyString>().map_err(|_| {
                            PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                                "Record keys must be strings",
                            )
                        })?;
                        keys.push(key.to_str()?.to_owned());
                        header_keys.push(key.unbind());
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
                    let selected = crate::helpers::select_indices(&keys, columns, &present)?;
                    pos_to_col = (0..keys.len())
                        .map(|p| match &selected {
                            Some(ix) => ix.iter().position(|&i| i == p),
                            None => Some(p),
                        })
                        .collect();
                    let mut headers = crate::helpers::apply_selection(keys, selected.as_ref());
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
                    let col_formats =
                        crate::format::resolve_column_formats(column_formats, &final_headers, py)?;
                    let built = crate::format::build_palettes(
                        &col_formats,
                        float_fmt.as_ref(),
                        &datetime_fmt,
                        layout.band_color.as_deref(),
                        index_mask(index_columns, &final_headers, &bold_fmt),
                    )?;
                    crate::format::apply_column_formats(worksheet, &built.0)?;
                    palettes = Some(built);
                    url_cols =
                        crate::helpers::resolve_url_columns(url_columns, &final_headers, py)?;
                    note_targets =
                        layout
                            .note_columns
                            .resolve(&final_headers, &worksheet.name(), py)?;
                    note_seen = vec![false; note_targets.len()];
                    headers_written = true;
                }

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
                for (pos, (key, value)) in row_dict.iter().enumerate() {
                    // Same key object at the same position means the column is
                    // known from the position. Otherwise look it up by name.
                    let col = if header_keys.get(pos).is_some_and(|k| k.is(&key)) {
                        pos_to_col[pos]
                    } else {
                        let name = key.cast::<PyString>().map_err(|_| {
                            PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                                "Record keys must be strings",
                            )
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
            if let Some(i) = note_seen.iter().position(|seen| !seen) {
                return Err(crate::options::value_err(format!(
                    "note_columns on sheet '{}': '{}' is in no record",
                    worksheet.name(),
                    note_targets[i].1
                )));
            }
        }

        WorksheetData::PandasDataFrame(df) => {
            write_dataframe(
                worksheet,
                py,
                df,
                &mut final_headers,
                &mut data_rows,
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
                false,
                "tolist",
                |dtype| {
                    let kind: String = dtype.getattr("kind")?.extract()?;
                    Ok(map_pandas_kind(kind.chars().next().unwrap_or('O')))
                },
            )?;
        }

        WorksheetData::PolarsDataFrame(df) => {
            write_dataframe(
                worksheet,
                py,
                df,
                &mut final_headers,
                &mut data_rows,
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
                true,
                "to_list",
                |dtype| Ok(polars_kind(&dtype.to_string())),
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
    layout.apply_totals(worksheet, &final_headers, data_rows, py)?;

    if freeze_row.is_some() || freeze_col.is_some() {
        worksheet
            .set_freeze_panes(freeze_row.unwrap_or(0), freeze_col.unwrap_or(0))
            .map_err(xlsx_err)?;
    }

    if autofit {
        worksheet.autofit();
    }
    crate::helpers::apply_column_widths(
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

fn map_pandas_kind(kind: char) -> ScalarKind {
    match kind {
        'i' | 'u' => ScalarKind::Int,
        'f' => ScalarKind::Float,
        'b' => ScalarKind::Bool,
        'M' => ScalarKind::Temporal,
        _ => ScalarKind::Other,
    }
}

/// Per-column accessor. `.tolist()`/`.to_list()` return Python lists, so
/// the fast path goes through `PyList` directly (`PyList_GET_ITEM`); the
/// generic branch is kept only for non-list iterables.
enum ColAccess<'py> {
    List(Bound<'py, pyo3::types::PyList>),
    Generic(Bound<'py, PyAny>),
}

impl<'py> ColAccess<'py> {
    fn get(&self, row: usize) -> PyResult<Bound<'py, PyAny>> {
        match self {
            ColAccess::List(list) => list.get_item(row),
            ColAccess::Generic(obj) => obj.get_item(row),
        }
    }
}

/// Shared row writer for Pandas and Polars paths. Both frameworks provide
/// per-column Python lists plus a per-column kind — the row-level dispatch
/// is identical, so a single helper handles both.
///
/// `col_formats` is a per-column slice of optional `Format`s resolved from
/// `column_formats`. When `Some`, the column format wins over `float_fmt` for
/// numeric/float columns, and is applied to string columns as well. Pass an
/// empty slice when no overrides are needed (byte-identical behaviour).
#[allow(clippy::too_many_arguments)]
fn write_df_rows<F>(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    py: Python,
    first_row: usize,
    nrows: usize,
    col_lists: &[Py<PyAny>],
    kind_at: F,
    date_cols: &mut [DateCol],
    plain: &crate::format::RowPalette,
    banded: Option<&crate::format::RowPalette>,
    layout: &crate::layout::SheetLayout,
    url_cols: &[crate::helpers::UrlCol],
    formula_cols: &[crate::formula::FormulaColumn],
    n_data_cols: usize,
    headers: &[String],
) -> PyResult<()>
where
    F: Fn(usize) -> ScalarKind,
{
    let bound_cols: Vec<ColAccess> = col_lists
        .iter()
        .map(|c| {
            let b = c.bind(py).clone();
            match b.cast_into::<pyo3::types::PyList>() {
                Ok(list) => ColAccess::List(list),
                Err(e) => ColAccess::Generic(e.into_inner()),
            }
        })
        .collect();

    // Per-column format override is fixed for the whole column *within a
    // palette* — resolve both variants once instead of per cell.
    let plain_cols: Vec<Option<&Format>> = (0..bound_cols.len()).map(|c| plain.col(c)).collect();
    let banded_cols: Vec<Option<&Format>> = match banded {
        Some(b) => (0..bound_cols.len()).map(|c| b.col(c)).collect(),
        None => Vec::new(),
    };
    let banding = layout.band_color.is_some();
    for row in 0..nrows {
        let row_u32 = layout.first_data_row() + (first_row + row) as u32;
        let use_band = layout.is_banded(row_u32);
        let pal = if use_band {
            banded.unwrap_or(plain)
        } else {
            plain
        };
        let overrides = if use_band && banded.is_some() {
            &banded_cols
        } else {
            &plain_cols
        };
        let (merged, merged_cols);
        let (row_pal, overrides) = match layout.row_format(row_u32) {
            Some(row_fmt) => {
                merged = pal.with_row_format(row_fmt);
                merged_cols = (0..bound_cols.len())
                    .map(|c| merged.col(c))
                    .collect::<Vec<_>>();
                (&merged, &merged_cols)
            }
            None => (pal, overrides),
        };
        let row_fmt = layout.row_format(row_u32);

        for (col_idx, col_list) in bound_cols.iter().enumerate() {
            let col_u16 = col_idx as u16;
            let item = col_list.get(row)?;
            // An `index_columns` column takes the bold twin of the palette.
            let pal = row_pal.for_col(col_idx);
            let index_col = !std::ptr::eq(pal, row_pal);
            let col_override = if index_col {
                pal.col(col_idx)
            } else {
                overrides[col_idx]
            };
            let text_fmt = pal.text.as_ref();
            let url_col = url_cols.get(col_idx).copied().unwrap_or_default();
            // Display text sits in another column of this same row.
            let url_text: Option<String> = match url_col.text_col {
                Some(ti) => bound_cols
                    .get(ti)
                    .and_then(|c| c.get(row).ok())
                    .and_then(|v| v.cast_into::<PyString>().ok())
                    .map(|v| v.to_string_lossy().into_owned()),
                None => None,
            };

            // Without pyarrow, a nullable pandas column yields `pd.NA` or
            // `pd.NaT`. Only a value that is not the column's own type pays
            // for the lookup; the cascade checks the Other kind itself.
            let kind = kind_at(col_idx);
            let missing = |native: bool| -> PyResult<bool> {
                Ok(!native && crate::helpers::is_pandas_missing(&item)?)
            };
            let is_missing = item.is_none()
                || match kind {
                    ScalarKind::Int => missing(item.is_instance_of::<PyInt>())?,
                    ScalarKind::Float => missing(item.is_instance_of::<PyFloat>())?,
                    ScalarKind::Bool => missing(item.is_instance_of::<PyBool>())?,
                    ScalarKind::Temporal => crate::cell::is_nat(&item)?,
                    ScalarKind::Other => false,
                };
            if is_missing {
                if layout.reps().na_text().is_empty() {
                    layout.unfilterable.mark_blank(col_u16);
                }
                write_string_opt(
                    worksheet,
                    row_u32,
                    col_u16,
                    layout.reps().na_text(),
                    col_override.or(text_fmt),
                )?;
                continue;
            }

            match kind {
                ScalarKind::Int => {
                    if layout.big_ints.write_py(
                        worksheet,
                        row_u32,
                        col_u16,
                        &item,
                        col_override.or(text_fmt),
                    )? {
                        layout.unfilterable.mark_number(col_u16);
                    }
                }
                ScalarKind::Float => {
                    let val: f64 = item.extract()?;
                    if val.is_finite() {
                        layout.unfilterable.mark_number(col_u16);
                    } else if layout.reps().text_for(val).is_none_or(|t| t.is_empty()) {
                        layout.unfilterable.mark_blank(col_u16);
                    }
                    write_num(
                        worksheet,
                        row_u32,
                        col_u16,
                        val,
                        col_override.or(pal.float.as_ref()),
                        layout.reps(),
                    )?;
                }
                ScalarKind::Bool => {
                    let val: bool = item.extract()?;
                    write_bool_opt(worksheet, row_u32, col_u16, val, col_override.or(text_fmt))?;
                }
                ScalarKind::Temporal
                    if item.cast::<PyDate>().is_ok() || item.cast::<PyTime>().is_ok() =>
                {
                    // With banding the shade has to ride on the cell, since a
                    // column format cannot alternate between rows.
                    // A row format rides on the cell for the same reason.
                    let dt_fmt = (banding || row_fmt.is_some() || index_col)
                        .then(|| col_override.unwrap_or(&pal.datetime));
                    let loc = || Loc::Column(headers.get(col_idx).map_or("?", String::as_str));
                    if let Ok(dt) = item.cast::<PyDateTime>() {
                        let excel_dt = py_datetime_to_excel(dt)?
                            .ok_or_else(|| py_calendar_err(&item, loc()))?;
                        write_datetime_opt(worksheet, row_u32, col_u16, &excel_dt, dt_fmt)?;
                    } else if let Ok(d) = item.cast::<PyDate>() {
                        let excel_dt =
                            py_date_to_excel(d)?.ok_or_else(|| py_calendar_err(&item, loc()))?;
                        write_datetime_opt(worksheet, row_u32, col_u16, &excel_dt, dt_fmt)?;
                    } else if let Ok(t) = item.cast::<PyTime>() {
                        // The datetime column format set for this column would
                        // show a time as a date in 1900, so the time format
                        // rides on every cell.
                        let excel_time = py_time_to_excel(t)?;
                        let fmt = col_override.unwrap_or(&pal.time);
                        write_datetime_opt(worksheet, row_u32, col_u16, &excel_time, Some(fmt))?;
                    }
                }
                // A polars Duration reaches here as a `timedelta`, which the
                // cascade refuses as the Arrow path does.
                ScalarKind::Temporal | ScalarKind::Other => {
                    crate::cell::refuse_nested(
                        &item,
                        Loc::Column(headers.get(col_idx).map_or("?", String::as_str)),
                    )?;
                    let mut sink = ExcelCell {
                        worksheet: &mut *worksheet,
                        row: row_u32,
                        col: col_u16,
                        text_fmt,
                        float_fmt: pal.float.as_ref(),
                        datetime_fmt: &pal.datetime,
                        time_fmt: &pal.time,
                        col_override,
                        date_cols: &mut *date_cols,
                        per_cell_datetime: banding,
                        headers,
                        record: None,
                        reps: layout.reps(),
                        is_url: url_col.link,
                        url_text: url_text.clone(),
                        big_ints: &layout.big_ints,
                        unfilterable: &layout.unfilterable,
                        row_fmt,
                        column_datetime: {
                            let q = plain.for_col(col_idx);
                            q.col(col_idx).unwrap_or(&q.datetime)
                        },
                        general: &pal.general,
                    };
                    classify_and_write(&item, &mut sink)?;
                }
            }
        }
        if !formula_cols.is_empty() {
            crate::formula::write_formula_row(
                worksheet,
                formula_cols,
                n_data_cols as u16,
                row_u32,
                layout.first_data_row(),
                &row_pal.formula_fmts(n_data_cols, formula_cols.len()),
            )?;
        }
    }
    Ok(())
}

/// Refuse a column whose dtype the Arrow writer refuses too. This path is
/// only taken when the Arrow export fails, and would otherwise write such a
/// column as `str()` of each value, or empty when every value is missing.
pub fn check_dtype(name: &str, dtype: &Bound<'_, PyAny>) -> PyResult<()> {
    let text = dtype.str()?.to_string();
    // pandas `timedelta64[ns]` and `duration[ns][pyarrow]`, polars `Duration`.
    let advice = if ["timedelta", "duration", "Duration"]
        .iter()
        .any(|p| text.starts_with(p))
    {
        crate::arrow_writer::DURATION_ADVICE
    } else if text.starts_with("period") {
        crate::arrow_writer::PERIOD_ADVICE
    } else if text.starts_with("interval")
        // Bytes and nested values, which the Arrow path refuses too: polars
        // `Binary`, `List(..)`, `Struct(..)`, `Array(..)` and pandas'
        // ArrowDtype forms.
        || text == "Binary"
        || ["List(", "Struct(", "Array(", "binary", "large_binary", "list<", "large_list<", "struct<", "fixed_size_list<"]
            .iter()
            .any(|p| text.starts_with(p))
    {
        crate::arrow_writer::CONVERT_ADVICE
    } else {
        return Ok(());
    };
    Err(crate::options::value_err(format!(
        "column '{name}' has dtype {text}, which cannot be written. {advice}"
    )))
}

/// Shared Pandas/Polars writer. Both expose `columns`, `dtypes`, `__len__`
/// and per-column series access; they differ only in the series accessor
/// method names and how a dtype maps to a [`ScalarKind`]. Those three points
/// are passed in so the surrounding orchestration lives in one place.
///
/// - `polars`: whether `df` is a polars frame, which reads a column with
///   `to_series(i)` where pandas uses `iloc[:, i]`
/// - `to_list_method`: `"tolist"` (Pandas) or `"to_list"` (Polars)
/// - `classify_dtype`: maps one dtype object to a `ScalarKind`
#[allow(clippy::too_many_arguments)]
fn write_dataframe<C>(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    py: Python,
    df: &Py<PyAny>,
    final_headers: &mut Vec<String>,
    data_rows: &mut u32,
    column_formats: Option<&Bound<'_, PyAny>>,
    float_fmt: Option<&Format>,
    datetime_fmt: &Format,
    bold_headers: bool,
    bold_fmt: &Format,
    index_columns: Option<&Vec<String>>,
    header_format: Option<&crate::format::Format>,
    layout: &crate::layout::SheetLayout,
    url_columns: Option<&Bound<'_, PyAny>>,
    formula_cols: &[crate::formula::FormulaColumn],
    columns: Option<&Vec<String>>,
    polars: bool,
    to_list_method: &str,
    classify_dtype: C,
) -> PyResult<()>
where
    C: Fn(&Bound<'_, PyAny>) -> PyResult<ScalarKind>,
{
    // A pandas column name need not be a string. The header is its `str()`,
    // as the Arrow export names the field. Columns are read by position:
    // labels such as `True` and `1` are equal, so a label can name two.
    let keys: Vec<Bound<'_, PyAny>> = df
        .bind(py)
        .getattr("columns")?
        .try_iter()?
        .collect::<PyResult<_>>()?;
    let all_headers: Vec<String> = keys
        .iter()
        .map(|k| k.str().map(|s| s.to_string()))
        .collect::<PyResult<_>>()?;
    let frame = df.bind(py);
    let column = |i: usize| -> PyResult<Bound<'_, PyAny>> {
        if polars {
            frame.call_method1("to_series", (i,))
        } else {
            frame
                .getattr("iloc")?
                .get_item((pyo3::types::PySlice::full(py), i))
        }
    };
    let selected =
        crate::helpers::select_indices(&all_headers, columns, &layout.note_columns.sources())?;
    // Each output column with its position in the frame, which is where its
    // dtype sits.
    let picked: Vec<(usize, String)> = match &selected {
        Some(ix) => ix.iter().map(|&i| (i, all_headers[i].clone())).collect(),
        None => all_headers.iter().cloned().enumerate().collect(),
    };
    if polars {
        let positions: Vec<usize> = picked.iter().map(|(i, _)| *i).collect();
        crate::utils::refuse_polars_far_years(df.bind(py), &positions)?;
    }
    let headers: Vec<String> = picked.iter().map(|(_, h)| h.clone()).collect();
    let n_data_cols = headers.len();
    *final_headers = headers.clone();
    crate::formula::append_formula_headers(final_headers, formula_cols)?;
    check_column_count(worksheet, final_headers)?;
    let dtypes = df.getattr(py, "dtypes")?;
    let dtypes_list: Vec<Bound<'_, PyAny>> =
        dtypes.bind(py).try_iter()?.collect::<Result<Vec<_>, _>>()?;
    // A note column must be text, as the Arrow path requires.
    for source in layout.note_columns.sources() {
        if let Some(pos) = all_headers.iter().position(|h| h == source) {
            if classify_dtype(&dtypes_list[pos])? != ScalarKind::Other {
                return Err(crate::options::value_err(format!(
                    "note_columns: '{source}' must be a text column, not {}; cast it to str first",
                    dtypes_list[pos]
                )));
            }
        }
    }

    write_all_headers(
        worksheet,
        layout.header_row,
        final_headers,
        bold_headers,
        bold_fmt,
        index_columns,
        header_format.map(|h| &h.inner),
        layout.row_format(layout.header_row),
    )?;

    layout.check_totals_label(final_headers)?;

    // The length is known up front, so a frame too long for the sheet is
    // refused before any column is converted or any row written.
    let nrows: usize = df.call_method0(py, "__len__")?.extract(py)?;
    let room = (LAST_ROW + 1).saturating_sub(layout.first_data_row()) as usize;
    if nrows > room {
        return Err(row_limit_err(
            worksheet,
            LAST_ROW + 1,
            layout.first_data_row(),
        ));
    }

    let mut col_kinds: Vec<ScalarKind> = Vec::with_capacity(headers.len());
    let mut series: Vec<Bound<'_, PyAny>> = Vec::with_capacity(headers.len());
    for (frame_idx, header) in &picked {
        check_dtype(header, &dtypes_list[*frame_idx])?;
        col_kinds.push(classify_dtype(&dtypes_list[*frame_idx])?);
        series.push(column(*frame_idx)?);
    }

    *data_rows = nrows as u32;

    let col_formats: Vec<Option<crate::format::Format>> =
        crate::format::resolve_column_formats(column_formats, final_headers, py)?;
    let (plain, banded) = crate::format::build_palettes(
        &col_formats,
        float_fmt,
        datetime_fmt,
        layout.band_color.as_deref(),
        index_mask(index_columns, final_headers, bold_fmt),
    )?;

    // Auto datetime column formats first, then explicit column_formats
    // override (constant memory: BEFORE writing data rows).
    for (col_idx, (kind, (frame_idx, _))) in col_kinds.iter().zip(&picked).enumerate() {
        // By dtype, as the Arrow path does, so a 0-row frame is no exception.
        // Numbers are marked as they are written.
        if matches!(kind, ScalarKind::Bool | ScalarKind::Temporal) {
            layout.unfilterable.mark(col_idx as u16);
        }
        // A polars Time column's cells carry the time format; the datetime
        // one would only show its header and empty cells as dates.
        // Bold for an `index_columns` column, so a totals cell keeps both.
        if *kind == ScalarKind::Temporal && dtypes_list[*frame_idx].to_string() != "Time" {
            worksheet
                .set_column_format(col_idx as u16, &plain.for_col(col_idx).datetime)
                .map_err(xlsx_err)?;
        }
    }
    crate::format::apply_column_formats(worksheet, &plain)?;

    let url_cols = crate::helpers::resolve_url_columns(url_columns, final_headers, py)?;

    // A temporal column has its datetime column format already.
    let mut date_cols: Vec<DateCol> = col_kinds
        .iter()
        .map(|k| match k {
            ScalarKind::Temporal => DateCol::Dates,
            _ => DateCol::Fresh,
        })
        .collect();
    // Each column is read as Python lists one block of rows at a time, so
    // memory stays at one block however long the frame is.
    const BLOCK: usize = 65536;
    for start in (0..nrows).step_by(BLOCK) {
        let len = BLOCK.min(nrows - start);
        let col_lists: Vec<Py<PyAny>> = series
            .iter()
            .zip(&headers)
            .map(|(s, name)| {
                if polars {
                    return Ok(s
                        .call_method1("slice", (start, len))?
                        .call_method0(to_list_method)
                        .map_err(|e| crate::utils::polars_read_err(e, name))?
                        .unbind());
                }
                let rows = pyo3::types::PySlice::new(py, start as isize, (start + len) as isize, 1);
                Ok(s.getattr("iloc")?
                    .get_item(rows)?
                    .call_method0(to_list_method)?
                    .unbind())
            })
            .collect::<PyResult<_>>()?;
        write_df_rows(
            worksheet,
            py,
            start,
            len,
            &col_lists,
            |col_idx| col_kinds[col_idx],
            &mut date_cols,
            &plain,
            banded.as_ref(),
            layout,
            &url_cols,
            formula_cols,
            n_data_cols,
            final_headers,
        )?;
    }

    for (col, source) in layout
        .note_columns
        .resolve(final_headers, &worksheet.name(), py)?
    {
        let pos = all_headers.iter().position(|h| h == source);
        let texts =
            column(pos.expect("checked by select_indices"))?.call_method0(to_list_method)?;
        for (row, text) in texts.try_iter()?.enumerate() {
            let row = layout.first_data_row() + row as u32;
            crate::notes::insert_text_py(worksheet, row, col, &text?, source)?;
        }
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
    T: for<'a> FromPyObject<'a, 'py, Error = PyErr>,
{
    keyed_get(dict, sheet)?
        .filter(|v| !v.is_none())
        .map(|v| crate::options::extract_as(&v, key, &format!("sheet '{sheet}'")))
        .transpose()
}

/// [`keyed_extract`] for `Format`, which has its own `FromPyObject` error type
/// and so does not fit that generic bound.
fn keyed_format(
    dict: Option<&Bound<'_, pyo3::types::PyDict>>,
    sheet: &str,
) -> PyResult<Option<crate::format::Format>> {
    match keyed_get(dict, sheet)? {
        Some(v) if !v.is_none() => Ok(Some(v.extract()?)),
        _ => Ok(None),
    }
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
                crate::helpers::warn_py(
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
            crate::helpers::warn_py(
                py,
                &format!(
                    "write_worksheets: {option} names no sheet: '{key}'{hint}; it is ignored."
                ),
            )?;
        }
    }
    Ok(())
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
    index_columns: Option<Vec<String>>,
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
    let mut workbook = crate::helpers::new_workbook();
    crate::buttons::warn_without_vba(
        py,
        buttons.as_ref().map(|b| b.as_any()),
        vba_project.is_some(),
    )?;
    crate::workbook_extras::apply_vba_project(py, &mut workbook, vba_project, &file_name)?;
    crate::helpers::apply_compression_level(&mut workbook, compression_level.as_ref())?;
    crate::workbook_extras::apply_properties(&mut workbook, properties.as_ref())?;
    let protection = crate::workbook_extras::parse_protection(protection.as_ref())?;
    let mut chartsheets = crate::charts::parse_chartsheets(chartsheets.as_ref())?;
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
    let mut taken = HashMap::new();
    for (sheet_name, records) in records_with_sheet_name {
        ensure_valid_sheet_name(&sheet_name)?;
        claim_sheet_name(&mut taken, &sheet_name)?;

        let dedupe = keyed_extract::<bool>(dedupe_strings.as_ref(), &sheet_name, "dedupe_strings")?
            .unwrap_or(false);

        let sheet_header_row =
            keyed_extract::<u32>(header_row.as_ref(), &sheet_name, "header_row")?.unwrap_or(0);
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
            keyed_format(totals_format.as_ref(), &sheet_name)?.map(|f| f.inner),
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
        // `SheetLayout::needs_buffered_rows`.
        let worksheet = if dedupe || layout.needs_buffered_rows() {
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

        let sheet_uniform =
            keyed_extract::<f64>(column_width.as_ref(), &sheet_name, "column_width")?;
        let sheet_spec: Option<Bound<'_, PyAny>> = keyed_get(column_widths.as_ref(), &sheet_name)?;

        let sheet_col_fmts: Option<Bound<'_, PyAny>> =
            keyed_get(column_formats.as_ref(), &sheet_name)?;
        let sheet_hdr_fmt = keyed_format(header_format.as_ref(), &sheet_name)?;

        let sheet_urls = keyed_get(url_columns.as_ref(), &sheet_name)?;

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
            keyed_extract::<Vec<String>>(columns.as_ref(), &sheet_name, "columns")?.as_ref(),
            py,
        )?;
        crate::workbook_extras::apply_protection(worksheet, protection.as_ref());
        if layout.view.is_selected() {
            selected.push(sheet_name.clone());
        }
        if layout.view.is_hidden() {
            hidden.push(sheet_name.clone());
        }
        written.insert(sheet_name, (headers, layout.header_row, rows));
    }

    // In position order, so each insert lands where it was asked to.
    chartsheets.sort_by_key(|c| c.position.unwrap_or(usize::MAX));
    for sheet in &chartsheets {
        ensure_valid_sheet_name(&sheet.name)?;
        claim_sheet_name(&mut taken, &sheet.name)?;
        let (headers, header_row, data_rows) = written.get(&sheet.source).ok_or_else(|| {
            crate::options::value_err(format!(
                "chartsheets['{}']: no data sheet named '{}'",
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
    index_columns: Option<Vec<String>>,
    autofit: bool,
    bold_headers: bool,
    column_width: Option<f64>,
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
    columns: Option<Vec<String>>,
    compression_level: Option<Bound<'_, PyAny>>,
    properties: Option<Bound<'_, pyo3::types::PyDict>>,
    protection: Option<Bound<'_, pyo3::types::PyDict>>,
    defined_names: Option<Bound<'_, pyo3::types::PyDict>>,
    table: Option<Bound<'_, PyAny>>,
    vba_project: Option<std::path::PathBuf>,
) -> PyResult<()> {
    // Wider than the cell types, so a negative value is a ValueError that
    // names the argument, as `freeze_panes` gives, not a bare OverflowError.
    let freeze_row: Option<u32> = freeze_row
        .map(|v| crate::options::extract_as(&v, "freeze_row", "write_worksheet"))
        .transpose()?;
    let freeze_col: Option<u16> = freeze_col
        .map(|v| crate::options::extract_as(&v, "freeze_col", "write_worksheet"))
        .transpose()?;
    let header_row: u32 = header_row
        .filter(|v| !v.is_none())
        .map(|v| crate::options::extract_as(&v, "header_row", "write_worksheet"))
        .transpose()?
        .unwrap_or(0);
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
    let mut workbook = crate::helpers::new_workbook();
    crate::buttons::warn_without_vba(py, buttons.as_ref(), vba_project.is_some())?;
    crate::workbook_extras::apply_vba_project(py, &mut workbook, vba_project, &file_name)?;
    crate::helpers::apply_compression_level(&mut workbook, compression_level.as_ref())?;
    crate::workbook_extras::apply_properties(&mut workbook, properties.as_ref())?;
    let protection = crate::workbook_extras::parse_protection(protection.as_ref())?;
    // Tables and filter criteria need the buffered writer; see
    // `SheetLayout::needs_buffered_rows`.
    let worksheet = if dedupe_strings || layout.needs_buffered_rows() {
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

    write_worksheet_content(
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
        py,
    )?;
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
