//! The pandas and polars path: a DataFrame read column by column as Python values.

use pyo3::prelude::*;
use pyo3::types::{PyBool, PyDate, PyDateTime, PyFloat, PyInt, PyString, PyTime};
use pyo3::{Py, PyAny, Python};
use rust_xlsxwriter::Format;

use crate::datetime::{py_calendar_err, py_date_to_excel, py_datetime_to_excel, py_time_to_excel};
use crate::errors::Loc;
use crate::errors::{check_column_count, row_limit_err, xlsx_err, LAST_ROW};
use crate::excel_write::{write_all_headers, write_num, write_opt};
use crate::value_cascade::classify_and_write;
use crate::worksheet::{index_mask, DateCol, ExcelCell};

/// Per-column scalar classification shared by the Pandas and Polars writers.
/// Resolved once per column (outside the row loop) to skip per-cell dtype
/// probing.
#[derive(Copy, Clone, PartialEq, Eq)]
pub(crate) enum ScalarKind {
    Int,
    Float,
    Bool,
    Temporal,
    Other,
}

/// Classify a Polars dtype from its stringified form. Cheaper than three
/// `call_method0("is_*")` Python round-trips per column.
pub(crate) fn polars_kind(dtype_str: &str) -> ScalarKind {
    if dtype_str.starts_with("Int") || dtype_str.starts_with("UInt") {
        ScalarKind::Int
    } else if dtype_str.starts_with("Float") {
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

pub(crate) fn map_pandas_kind(kind: char) -> ScalarKind {
    match kind {
        'i' | 'u' => ScalarKind::Int,
        'f' => ScalarKind::Float,
        'b' => ScalarKind::Bool,
        'M' => ScalarKind::Temporal,
        _ => ScalarKind::Other,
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
    url_cols: &[crate::excel_write::UrlCol],
    formula_cols: &[crate::formula::FormulaColumn],
    n_data_cols: usize,
    headers: &[String],
) -> PyResult<()>
where
    F: Fn(usize) -> ScalarKind,
{
    // `.tolist()` and `.to_list()` return lists, read with `PyList_GET_ITEM`.
    let bound_cols: Vec<Bound<'_, pyo3::types::PyList>> = col_lists
        .iter()
        .map(|c| Ok(c.bind(py).cast::<pyo3::types::PyList>()?.clone()))
        .collect::<PyResult<_>>()?;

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
            let item = col_list.get_item(row)?;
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
                    .and_then(|c| c.get_item(row).ok())
                    .and_then(|v| v.cast_into::<PyString>().ok())
                    .map(|v| v.to_string_lossy().into_owned()),
                None => None,
            };

            // Without pyarrow, a nullable pandas column yields `pd.NA` or
            // `pd.NaT`. Only a value that is not the column's own type pays
            // for the lookup; the cascade checks the Other kind itself.
            let kind = kind_at(col_idx);
            let missing = |native: bool| -> PyResult<bool> {
                Ok(!native && crate::value_cascade::is_pandas_missing(&item)?)
            };
            let is_missing = item.is_none()
                || match kind {
                    ScalarKind::Int => missing(item.is_instance_of::<PyInt>())?,
                    ScalarKind::Float => missing(item.is_instance_of::<PyFloat>())?,
                    ScalarKind::Bool => missing(item.is_instance_of::<PyBool>())?,
                    ScalarKind::Temporal => crate::value_cascade::is_nat(&item)?,
                    ScalarKind::Other => false,
                };
            if is_missing {
                if layout.reps().na_text().is_empty() {
                    layout.unfilterable.mark_blank(col_u16);
                }
                write_opt(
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
                    write_opt(worksheet, row_u32, col_u16, val, col_override.or(text_fmt))?;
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
                        write_opt(worksheet, row_u32, col_u16, &excel_dt, dt_fmt)?;
                    } else if let Ok(d) = item.cast::<PyDate>() {
                        let excel_dt =
                            py_date_to_excel(d)?.ok_or_else(|| py_calendar_err(&item, loc()))?;
                        write_opt(worksheet, row_u32, col_u16, &excel_dt, dt_fmt)?;
                    } else if let Ok(t) = item.cast::<PyTime>() {
                        // The datetime column format set for this column would
                        // show a time as a date in 1900, so the time format
                        // rides on every cell.
                        let excel_time = py_time_to_excel(t)?;
                        let fmt = col_override.unwrap_or(&pal.time);
                        write_opt(worksheet, row_u32, col_u16, &excel_time, Some(fmt))?;
                    }
                }
                // A polars Duration reaches here as a `timedelta`, which the
                // cascade refuses as the Arrow path does.
                ScalarKind::Temporal | ScalarKind::Other => {
                    crate::value_cascade::refuse_nested(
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
/// and per-column series access; `polars` picks the accessor names
/// (`to_series(i)` and `to_list` against `iloc[:, i]` and `tolist`) and how a
/// dtype maps to a [`ScalarKind`].
#[allow(clippy::too_many_arguments)]
pub(crate) fn write_dataframe(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    py: Python,
    df: &Py<PyAny>,
    final_headers: &mut Vec<String>,
    data_rows: &mut u32,
    date_mask: &mut Vec<bool>,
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
) -> PyResult<()> {
    let to_list_method = if polars { "to_list" } else { "tolist" };
    let classify_dtype = |dtype: &Bound<'_, PyAny>| -> PyResult<ScalarKind> {
        if polars {
            return Ok(polars_kind(&dtype.to_string()));
        }
        let kind: String = dtype.getattr("kind")?.extract()?;
        Ok(map_pandas_kind(kind.chars().next().unwrap_or('O')))
    };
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
        crate::columns::select_indices(&all_headers, columns, &layout.note_columns.sources())?;
    // Each output column with its position in the frame, which is where its
    // dtype sits.
    let picked: Vec<(usize, String)> = match &selected {
        Some(ix) => ix.iter().map(|&i| (i, all_headers[i].clone())).collect(),
        None => all_headers.iter().cloned().enumerate().collect(),
    };
    if polars {
        let positions: Vec<usize> = picked.iter().map(|(i, _)| *i).collect();
        crate::dataframe::refuse_polars_far_years(df.bind(py), &positions)?;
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

    let col_formats: Vec<Option<crate::format::Format>> = crate::format::resolve_column_formats(
        column_formats,
        final_headers,
        &worksheet.name(),
        py,
    )?;
    let (plain, banded) = crate::format::build_palettes(
        &col_formats,
        float_fmt,
        datetime_fmt,
        layout.band_color.as_deref(),
        index_mask(index_columns, final_headers, bold_fmt),
    )?;

    // Auto datetime column formats first, then explicit column_formats
    // override (constant memory: BEFORE writing data rows).
    let mut set_dates = vec![false; headers.len()];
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
            set_dates[col_idx] = true;
            worksheet
                .set_column_format(col_idx as u16, &plain.for_col(col_idx).datetime)
                .map_err(xlsx_err)?;
        }
    }
    crate::format::apply_column_formats(worksheet, &plain)?;
    let own = |c: usize| plain.col(c).is_none();
    // The header row is still open in constant-memory mode.
    let early: Vec<bool> = (0..set_dates.len())
        .map(|c| set_dates[c] && own(c))
        .collect();
    crate::worksheet::DateGuard::new(early, index_columns, final_headers).headers(
        worksheet,
        layout,
        final_headers,
        bold_headers,
        header_format,
    )?;

    let url_cols =
        crate::excel_write::resolve_url_columns(url_columns, final_headers, &worksheet.name(), py)?;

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
                        .map_err(|e| crate::errors::polars_read_err(e, name))?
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
    // An object column takes its datetime format at its first datetime.
    *date_mask = (0..set_dates.len())
        .map(|c| {
            own(c)
                && (set_dates[c]
                    || col_kinds[c] != ScalarKind::Temporal && date_cols[c] == DateCol::Dates)
        })
        .collect();
    Ok(())
}

/// `true` for a pandas DataFrame; see `_timezones.frame_kind`.
pub fn is_pandas_frame(data: &Bound<'_, PyAny>) -> PyResult<bool> {
    let py = data.py();
    let kind = py
        .import("rustpy_xlsxwriter._timezones")?
        .getattr("frame_kind")?
        .call1((data,))?;
    kind.eq("pandas")
}

/// `true` for a frame read the polars way, by `get_column`. A pandas frame
/// (`_timezones.frame_kind`) never is: it shows its columns as attributes, so
/// a column named `get_column` would pass the attribute test.
pub fn is_polars_frame(data: &Bound<'_, PyAny>) -> PyResult<bool> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = data.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("frame_kind")?
            .unbind())
    })?;
    Ok(!helper.call1(py, (data,))?.bind(py).eq("pandas")? && data.hasattr("get_column")?)
}

/// Refuse a pandas or polars object that is not a DataFrame (a `Series`, a
/// `LazyFrame`) with a `TypeError`; see `_timezones.refuse_unsupported`.
pub fn refuse_unsupported_data(data: &Bound<'_, PyAny>) -> PyResult<()> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = data.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("refuse_unsupported")?
            .unbind())
    })?;
    helper.call1(py, (data,))?;
    Ok(())
}

/// Refuse a polars date outside the years 1 to 9999 in the columns at
/// `positions`, which the column-by-column paths cannot read; see
/// `_timezones.refuse_polars_far_years`.
pub fn refuse_polars_far_years(frame: &Bound<'_, PyAny>, positions: &[usize]) -> PyResult<()> {
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = frame.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("refuse_polars_far_years")?
            .unbind())
    })?;
    helper.call1(py, (frame, positions.to_vec()))?;
    Ok(())
}
