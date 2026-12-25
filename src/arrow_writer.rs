use arrow_array::cast::AsArray;
use arrow_array::types::*;
use arrow_array::{Array, ArrayRef, BooleanArray, RecordBatch};
use arrow_schema::{DataType, Field, Schema, TimeUnit};
use pyo3::prelude::*;
use rust_xlsxwriter::{ExcelDateTime, Format, Worksheet};

use crate::csv_text::write_csv_escaped_guarded;
use crate::errors::xlsx_err;
use crate::excel_write::{write_bool_opt, write_num, write_number_opt, write_string_opt};
use crate::options::value_err;

/// Column type classification done once (outside the row loop) to avoid
/// paying `match data_type()` on every cell.
#[derive(Copy, Clone)]
enum ColKind {
    Int8,
    Int16,
    Int32,
    Int64,
    UInt8,
    UInt16,
    UInt32,
    UInt64,
    Float16,
    Float32,
    Float64,
    Bool,
    Utf8,
    LargeUtf8,
    Utf8View,
    Date32,
    Date64,
    /// The flag is set when the column has a timezone. Arrow stores those
    /// values as UTC instants.
    Timestamp(TimeUnit, bool),
    /// Time of day. The unit also picks the array type: seconds and
    /// milliseconds are `Time32`, microseconds and nanoseconds `Time64`.
    Time(TimeUnit),
    /// Decimals carry their scale; the value is written as the nearest `f64`.
    Decimal32(i8),
    Decimal64(i8),
    Decimal128(i8),
    Decimal256(i8),
    /// The all-null type. Every cell is blank.
    Null,
}

/// Shared with the records writers, so a value they refuse is explained the
/// same way as the Arrow column type.
pub const DURATION_ADVICE: &str = "Excel and CSV have no duration type, and a guess at the unit \
     would be silently wrong. Cast the column to a string, or to a number of seconds, first.";
pub const CONVERT_ADVICE: &str = "Convert the column to a string or a number first.";
pub const PERIOD_ADVICE: &str = "Convert it with `.dt.to_timestamp()` for a date, or \
     `.astype(str)` for text such as 2026-01.";

/// The error for a column this writer cannot represent.
///
/// These columns used to be written as empty cells with no error, so the
/// message says so: a caller whose export "worked" before needs to know the
/// earlier files were missing this column.
fn unsupported(name: &str, dt: &DataType, advice: &str) -> PyErr {
    value_err(format!(
        "column '{name}' has Arrow type {dt}, which cannot be written. {advice} \
         (Earlier versions wrote this column as empty cells without an error.)"
    ))
}

/// Map a column's Arrow type onto the accessor that reads it, or refuse it.
///
/// A dictionary column (pandas `category`, polars `Categorical` and `Enum`) is
/// classified by its value type; [`Col::new`] unwraps the dictionary.
fn classify(name: &str, dt: &DataType) -> PyResult<ColKind> {
    Ok(match dt {
        DataType::Int8 => ColKind::Int8,
        DataType::Int16 => ColKind::Int16,
        DataType::Int32 => ColKind::Int32,
        DataType::Int64 => ColKind::Int64,
        DataType::UInt8 => ColKind::UInt8,
        DataType::UInt16 => ColKind::UInt16,
        DataType::UInt32 => ColKind::UInt32,
        DataType::UInt64 => ColKind::UInt64,
        DataType::Float16 => ColKind::Float16,
        DataType::Float32 => ColKind::Float32,
        DataType::Float64 => ColKind::Float64,
        DataType::Boolean => ColKind::Bool,
        DataType::Utf8 => ColKind::Utf8,
        DataType::LargeUtf8 => ColKind::LargeUtf8,
        DataType::Utf8View => ColKind::Utf8View,
        DataType::Date32 => ColKind::Date32,
        DataType::Date64 => ColKind::Date64,
        DataType::Timestamp(unit, tz) => ColKind::Timestamp(*unit, tz.is_some()),
        // Only these four pairings are valid Arrow. Matching them exactly
        // matters: `as_primitive` panics when the array is not the type asked.
        DataType::Time32(unit @ (TimeUnit::Second | TimeUnit::Millisecond))
        | DataType::Time64(unit @ (TimeUnit::Microsecond | TimeUnit::Nanosecond)) => {
            ColKind::Time(*unit)
        }
        DataType::Decimal32(_, scale) => ColKind::Decimal32(*scale),
        DataType::Decimal64(_, scale) => ColKind::Decimal64(*scale),
        DataType::Decimal128(_, scale) => ColKind::Decimal128(*scale),
        DataType::Decimal256(_, scale) => ColKind::Decimal256(*scale),
        DataType::Null => ColKind::Null,
        DataType::Dictionary(_, value) if !matches!(**value, DataType::Dictionary(..)) => {
            classify(name, value)?
        }
        DataType::Duration(_) => return Err(unsupported(name, dt, DURATION_ADVICE)),
        other => return Err(unsupported(name, other, CONVERT_ADVICE)),
    })
}

/// Refuse an Arrow extension type the writer does not know.
///
/// An extension reaches the writer as its storage type, and the storage is an
/// encoding: a pandas `Period` is int64 periods since 1970, so January 2026
/// was written as 672. `arrow.json` is the exception, since its storage is the
/// JSON text itself.
fn check_extension(field: &Field) -> PyResult<()> {
    let Some(name) = field.metadata().get("ARROW:extension:name") else {
        return Ok(());
    };
    if name == "arrow.json" {
        return Ok(());
    }
    if name == "arrow.uuid" {
        return Err(value_err(format!(
            "column '{}' holds UUIDs, which this Arrow stream carries as 16 raw bytes. \
             Convert the column to str first (a pandas DataFrame is converted \
             automatically).",
            field.name()
        )));
    }
    let advice = if name == "pandas.period" {
        PERIOD_ADVICE
    } else {
        "Its stored values are an encoding, not the values themselves. Convert the \
         column to a string or a number first."
    };
    Err(value_err(format!(
        "column '{}' has the Arrow extension type '{name}', which cannot be written. \
         {advice} (Earlier versions wrote the encoded values without an error.)",
        field.name()
    )))
}

/// Refuse a schema with a column the writer cannot represent, before anything
/// is written.
///
/// Checking up front keeps a bad column from leaving half a file behind, and
/// covers a frame with no rows, which never reaches the per-batch code.
/// `indices` limits the check to the selected columns.
pub fn check_schema(schema: &Schema, indices: Option<&[usize]>) -> PyResult<()> {
    let fields = schema.fields();
    let check = |i: usize| {
        // A pandas frame's UUIDs go to the column-by-column writer, which
        // writes their text; see `check_object_timestamps`.
        if is_uuid(&fields[i]) {
            return Ok(());
        }
        check_extension(&fields[i])?;
        classify(fields[i].name(), fields[i].data_type()).map(|_| ())
    };
    match indices {
        Some(ix) => ix.iter().try_for_each(|&i| check(i)),
        None => (0..fields.len()).try_for_each(check),
    }
}

/// An `arrow.uuid` column: pyarrow exports a pandas column of `uuid.UUID` so.
fn is_uuid(field: &Field) -> bool {
    field
        .metadata()
        .get("ARROW:extension:name")
        .is_some_and(|n| n == "arrow.uuid")
}

/// [`crate::columns::select_indices`] over the columns of `schema` that hold
/// data. A pandas frame's Arrow export adds its index as columns when the
/// index is named or is not a plain range, and lists them in the `pandas`
/// schema metadata. They are left out, as the column-by-column writer leaves
/// out the index, so a frame writes the same columns whichever path takes it.
/// Only a pandas `source` loses them: any other stream carrying the metadata,
/// such as `pa.Table.from_pandas`, lists them among its own columns.
pub fn select_data_columns(
    source: &Bound<'_, PyAny>,
    schema: &Schema,
    columns: Option<&Vec<String>>,
    read_only: &[&str],
) -> PyResult<Option<Vec<usize>>> {
    let names: Vec<String> = schema.fields().iter().map(|f| f.name().clone()).collect();
    let index = pandas_index_columns(source, schema)?;
    // pyarrow appends the index fields last, and a data column may share an
    // index's name, so they are dropped by position.
    let n_data = names.len().saturating_sub(index.len());
    if index.is_empty() || names[n_data..] != index[..] {
        return crate::columns::select_indices(&names, columns, read_only);
    }
    Ok(Some(
        crate::columns::select_indices(&names[..n_data], columns, read_only)?
            .unwrap_or_else(|| (0..n_data).collect()),
    ))
}

/// `true` when `obj` is a pandas object or a subclass of one.
fn is_pandas(obj: &Bound<'_, PyAny>) -> PyResult<bool> {
    for cls in obj.get_type().mro().iter() {
        let module = cls.getattr(pyo3::intern!(obj.py(), "__module__"))?;
        if module
            .extract::<&str>()
            .is_ok_and(|m| m.starts_with("pandas"))
        {
            return Ok(true);
        }
    }
    Ok(false)
}

/// The index columns pandas listed in the schema's `pandas` metadata. A
/// `RangeIndex` is listed as a dict and is not a column, so only names count.
fn pandas_index_columns(source: &Bound<'_, PyAny>, schema: &Schema) -> PyResult<Vec<String>> {
    let Some(meta) = schema.metadata().get("pandas") else {
        return Ok(Vec::new());
    };
    if !is_pandas(source)? {
        return Ok(Vec::new());
    }
    let py = source.py();
    let parsed = py.import("json")?.call_method1("loads", (meta,))?;
    let Ok(index) = parsed.get_item("index_columns") else {
        return Ok(Vec::new());
    };
    Ok(index
        .try_iter()?
        .filter_map(|entry| entry.ok()?.extract::<String>().ok())
        .collect())
}

/// The selected columns that hold timezone-aware timestamps, as
/// `(name, zone)`.
pub fn aware_timestamp_columns(
    schema: &Schema,
    indices: Option<&[usize]>,
) -> Vec<(String, String)> {
    let fields = schema.fields();
    let aware = |i: usize| match fields[i].data_type() {
        DataType::Timestamp(_, Some(tz)) => Some((fields[i].name().clone(), tz.to_string())),
        DataType::Dictionary(_, v) => match v.as_ref() {
            DataType::Timestamp(_, Some(tz)) => Some((fields[i].name().clone(), tz.to_string())),
            _ => None,
        },
        _ => None,
    };
    match indices {
        Some(ix) => ix.iter().filter_map(|&i| aware(i)).collect(),
        None => (0..fields.len()).filter_map(aware).collect(),
    }
}

/// Check the pandas object columns pyarrow exports wrongly: a `Timestamp`
/// outside the years 1 to 9999 (from its placeholder year, 1971 or 1972), a
/// `datetime64` with a unit multiplier, and a value of another kind than the
/// one pyarrow picked from the column's first value (a datetime in a date
/// column, naive and aware values mixed, an aware time, a number or text in
/// a temporal column, a bool in a number column). A naive year below 0
/// or past 9999 is refused with `err`, as the object paths refuse it. `Ok(true)` asks the
/// caller to write the frame column by column instead, which handles the
/// rest. Only object columns are read, in Python, by
/// `_timezones.misread_timestamp`.
pub fn check_object_timestamps(
    frame: &Bound<'_, PyAny>,
    schema: &Schema,
    indices: Option<&[usize]>,
    err: impl Fn(crate::errors::Loc<'_>, &str, &str) -> PyErr,
) -> PyResult<bool> {
    let fields = schema.fields();
    let selected: Vec<usize> = match indices {
        Some(ix) => ix.to_vec(),
        None => (0..fields.len()).collect(),
    };
    // UUIDs are written as their text by the column-by-column writer, which
    // only a pandas frame can take.
    if let Some(&i) = selected.iter().find(|&&i| is_uuid(&fields[i])) {
        if crate::dataframe::is_pandas_frame(frame)? {
            return Ok(true);
        }
        check_extension(&fields[i])?;
    }
    let kind = |i: usize| {
        let dt = match fields[i].data_type() {
            DataType::Dictionary(_, v) => v.as_ref(),
            dt => dt,
        };
        match dt {
            DataType::Timestamp(_, None) => Some((i, "naive")),
            DataType::Timestamp(_, Some(_)) => Some((i, "aware")),
            DataType::Date32 | DataType::Date64 => Some((i, "date")),
            DataType::Time32(_) | DataType::Time64(_) => Some((i, "time")),
            dt if dt.is_numeric() => Some((i, "number")),
            _ => None,
        }
    };
    let positions: Vec<(usize, &str)> = match indices {
        Some(ix) => ix.iter().filter_map(|&i| kind(i)).collect(),
        None => (0..fields.len()).filter_map(kind).collect(),
    };
    if positions.is_empty() {
        return Ok(false);
    }
    static HELPER: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let py = frame.py();
    let helper = HELPER.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("misread_timestamp")?
            .unbind())
    })?;
    let found: Option<(usize, Bound<'_, PyAny>, bool)> =
        helper.call1(py, (frame, positions))?.extract(py)?;
    match found {
        Some((i, value, true)) => Err(err(
            crate::errors::Loc::Column(fields[i].name()),
            &crate::datetime::iso_text(&value),
            crate::datetime::WRONG_YEAR_NOTE,
        )),
        Some(_) => Ok(true),
        None => Ok(false),
    }
}

/// One column of a batch, ready to read cell by cell.
///
/// For a dictionary column, `values` is the dictionary, `keys` maps each row to
/// its entry in it, and `dict` is the column itself, whose nulls (a null key)
/// `values` cannot show. Otherwise `values` is the column and a row is its own
/// position.
struct Col {
    values: ArrayRef,
    keys: Option<Vec<usize>>,
    dict: Option<ArrayRef>,
    kind: ColKind,
}

impl Col {
    fn new(name: &str, array: &ArrayRef) -> PyResult<Col> {
        let kind = classify(name, array.data_type())?;
        Ok(match array.as_any_dictionary_opt() {
            Some(dict) => Col {
                values: dict.values().clone(),
                // `normalized_keys` panics on an empty dictionary. Only an
                // all-null column has one, and with no keys every row reads
                // as null in `at`.
                keys: Some(if dict.values().is_empty() {
                    Vec::new()
                } else {
                    dict.normalized_keys()
                }),
                dict: Some(array.clone()),
                kind,
            },
            None => Col {
                values: array.clone(),
                keys: None,
                dict: None,
                kind,
            },
        })
    }

    /// Where row `row`'s value sits in `values`, or `None` for a null.
    #[inline]
    fn at(&self, row: usize) -> Option<usize> {
        // A Null array has no validity buffer, so `is_null` says false for
        // every row of it.
        if matches!(self.kind, ColKind::Null) {
            return None;
        }
        let idx = match &self.keys {
            None => row,
            Some(keys) => {
                if self.dict.as_ref().is_some_and(|d| d.is_null(row)) {
                    return None;
                }
                *keys.get(row)?
            }
        };
        (!self.values.is_null(idx)).then_some(idx)
    }

    /// The text at `idx`, if this is a string column.
    fn str_at(&self, idx: usize) -> Option<&str> {
        match self.kind {
            ColKind::Utf8 => Some(self.values.as_string::<i32>().value(idx)),
            ColKind::LargeUtf8 => Some(self.values.as_string::<i64>().value(idx)),
            ColKind::Utf8View => Some(self.values.as_string_view().value(idx)),
            _ => None,
        }
    }
}

/// Refuse a note column that is not text, before any row is written.
/// A dictionary of text, such as a polars Categorical, is text, and a Null
/// column, which pandas makes of an object column of only `None`, is no notes.
pub fn check_text_column(schema: &Schema, idx: usize) -> PyResult<()> {
    let field = schema.field(idx);
    match classify(field.name(), field.data_type()) {
        Ok(ColKind::Utf8 | ColKind::LargeUtf8 | ColKind::Utf8View | ColKind::Null) => Ok(()),
        _ => Err(value_err(format!(
            "note_columns: '{}' must be a text column, not {}; cast it to str first",
            field.name(),
            field.data_type()
        ))),
    }
}

/// Each non-null text in column `idx`, with its row in the batch. The column
/// has passed [`check_text_column`].
pub fn for_each_text(
    batch: &RecordBatch,
    idx: usize,
    mut f: impl FnMut(usize, &str) -> PyResult<()>,
) -> PyResult<()> {
    let col = Col::new(batch.schema().field(idx).name(), batch.column(idx))?;
    for row in 0..batch.num_rows() {
        if let Some(text) = col.at(row).and_then(|i| col.str_at(i)) {
            f(row, text)?;
        }
    }
    Ok(())
}

fn batch_cols(batch: &RecordBatch) -> PyResult<Vec<Col>> {
    let schema = batch.schema();
    (0..batch.num_columns())
        .map(|c| Col::new(schema.field(c).name(), batch.column(c)))
        .collect()
}

/// A decimal value's exact text, with as many fractional digits as its scale.
fn decimal_text<T: DecimalType>(values: &ArrayRef, idx: usize, scale: i8) -> String {
    T::format_decimal(values.as_primitive::<T>().value(idx), 0, scale)
}

/// The nearest `f64` to a decimal value.
///
/// Goes through the decimal's text so the result is correctly rounded: dividing
/// the unscaled integer by a power of ten rounds twice once that integer is
/// past 2^53.
fn decimal_f64<T: DecimalType>(values: &ArrayRef, idx: usize, scale: i8) -> PyResult<f64> {
    let text = decimal_text::<T>(values, idx, scale);
    text.parse()
        .map_err(|_| value_err(format!("cannot read decimal value '{text}' as a number")))
}

fn decimal_at(col: &Col, idx: usize) -> PyResult<Option<f64>> {
    Ok(Some(match col.kind {
        ColKind::Decimal32(s) => decimal_f64::<Decimal32Type>(&col.values, idx, s)?,
        ColKind::Decimal64(s) => decimal_f64::<Decimal64Type>(&col.values, idx, s)?,
        ColKind::Decimal128(s) => decimal_f64::<Decimal128Type>(&col.values, idx, s)?,
        ColKind::Decimal256(s) => decimal_f64::<Decimal256Type>(&col.values, idx, s)?,
        _ => return Ok(None),
    }))
}

/// A time-of-day value as `(hour, minute, second, nanosecond)`.
fn time_parts(values: &ArrayRef, unit: TimeUnit, idx: usize) -> (u32, u32, u32, u32) {
    let nanos: i64 = match unit {
        TimeUnit::Second => {
            values.as_primitive::<Time32SecondType>().value(idx) as i64 * 1_000_000_000
        }
        TimeUnit::Millisecond => {
            values.as_primitive::<Time32MillisecondType>().value(idx) as i64 * 1_000_000
        }
        TimeUnit::Microsecond => values.as_primitive::<Time64MicrosecondType>().value(idx) * 1_000,
        TimeUnit::Nanosecond => values.as_primitive::<Time64NanosecondType>().value(idx),
    };
    // A valid time is within one day; clamp rather than wrap anything else.
    let nanos = nanos.clamp(0, 86_400 * 1_000_000_000 - 1);
    let secs = (nanos / 1_000_000_000) as u32;
    (
        secs / 3600,
        secs % 3600 / 60,
        secs % 60,
        (nanos % 1_000_000_000) as u32,
    )
}

/// Write one temporal cell. `dt_fmt` is only attached when banding is on —
/// otherwise the column format set before the first row already carries the
/// number format.
///
/// `value` is `None` when Excel's calendar cannot hold the value, and that
/// raises `out_of_range()`. It used to write an empty cell, while the same
/// value from a list of dicts raised.
fn write_temporal(
    worksheet: &mut Worksheet,
    row: u32,
    col: u16,
    value: Option<rust_xlsxwriter::ExcelDateTime>,
    banding: bool,
    dt_fmt: &Format,
    out_of_range: impl FnOnce() -> PyErr,
) -> PyResult<()> {
    match value {
        Some(dt) => crate::excel_write::write_datetime_opt(
            worksheet,
            row,
            col,
            &dt,
            banding.then_some(dt_fmt),
        ),
        None => Err(out_of_range()),
    }
}

/// The error for a date Excel cannot store, naming the column and the value.
fn out_of_range(name: &str, col: &Col, idx: usize) -> PyErr {
    let value = expanded_iso(col, idx).unwrap_or_else(|| "the value".to_string());
    crate::datetime::calendar_err(
        crate::errors::Loc::Column(name),
        &value,
        " (Earlier versions wrote it as an empty cell without an error.)",
    )
}

/// Mark the columns of a batch that get a number cell. A missing value, a
/// NaN, an infinity and an int past 2^53 are written as text, so a numeric
/// column of only those holds no number. Stops at a column's first number.
fn mark_numbers(cols: &[Col], num_rows: usize, unfilterable: &crate::filter::Unfilterable) {
    use crate::excel_write::MAX_EXACT_INT;
    for (c, col) in cols.iter().enumerate() {
        let numeric = !matches!(
            col.kind,
            ColKind::Bool
                | ColKind::Utf8
                | ColKind::LargeUtf8
                | ColKind::Utf8View
                | ColKind::Date32
                | ColKind::Date64
                | ColKind::Timestamp(..)
                | ColKind::Time(_)
                | ColKind::Null
        );
        if !numeric || unfilterable.has_numbers(c) {
            continue;
        }
        let v = &col.values;
        let number = |i: usize| match col.kind {
            ColKind::Int8
            | ColKind::Int16
            | ColKind::Int32
            | ColKind::UInt8
            | ColKind::UInt16
            | ColKind::UInt32 => true,
            ColKind::Int64 => {
                v.as_primitive::<Int64Type>().value(i).unsigned_abs() <= MAX_EXACT_INT
            }
            ColKind::UInt64 => v.as_primitive::<UInt64Type>().value(i) <= MAX_EXACT_INT,
            ColKind::Float16 => v
                .as_primitive::<Float16Type>()
                .value(i)
                .to_f64()
                .is_finite(),
            ColKind::Float32 => v.as_primitive::<Float32Type>().value(i).is_finite(),
            ColKind::Float64 => v.as_primitive::<Float64Type>().value(i).is_finite(),
            ColKind::Decimal32(_)
            | ColKind::Decimal64(_)
            | ColKind::Decimal128(_)
            | ColKind::Decimal256(_) => {
                decimal_at(col, i).is_ok_and(|n| n.is_some_and(f64::is_finite))
            }
            _ => false,
        };
        if (0..num_rows).any(|r| col.at(r).is_some_and(number)) {
            unfilterable.mark_number(c as u16);
        }
    }
}

/// Mark the columns of a batch that get a blank cell: a null with a blank
/// `na_rep`, a NaN or infinity whose text is blank, or an empty string.
fn mark_blanks(
    cols: &[Col],
    num_rows: usize,
    unfilterable: &crate::filter::Unfilterable,
    reps: crate::excel_write::NumReps<'_>,
) {
    let na_blank = reps.na_text().is_empty();
    let blank_num = |f: f64| !f.is_finite() && reps.text_for(f).is_none_or(|t| t.is_empty());
    for (c, col) in cols.iter().enumerate() {
        if unfilterable.has_blanks(c) {
            continue;
        }
        let v = &col.values;
        let blank = |r: usize| match col.at(r) {
            None => na_blank,
            Some(i) => match col.kind {
                ColKind::Float16 => blank_num(v.as_primitive::<Float16Type>().value(i).to_f64()),
                ColKind::Float32 => blank_num(f64::from(v.as_primitive::<Float32Type>().value(i))),
                ColKind::Float64 => blank_num(v.as_primitive::<Float64Type>().value(i)),
                _ => col.str_at(i).is_some_and(str::is_empty),
            },
        };
        if (0..num_rows).any(blank) {
            unfilterable.mark_blank(c as u16);
        }
    }
}

/// Write an Arrow `RecordBatch` starting at `start_row`.
/// Column types are classified once; each cell dispatches on the cached kind.
///
/// `plain` and `banded` carry the per-column `Format`s resolved from
/// `column_formats`. When a column has an explicit format, it wins over the
/// sheet-wide float, datetime and time formats.
#[allow(clippy::too_many_arguments)]
pub fn write_arrow_batch(
    worksheet: &mut Worksheet,
    batch: &RecordBatch,
    start_row: u32,
    plain: &crate::format::RowPalette,
    banded: Option<&crate::format::RowPalette>,
    layout: &crate::layout::SheetLayout,
    url_cols: &[crate::excel_write::UrlCol],
    formula_cols: &[crate::formula::FormulaColumn],
    n_data_cols: usize,
) -> PyResult<()> {
    let num_cols = batch.num_columns();
    let num_rows = batch.num_rows();

    let schema = batch.schema();
    let cols = batch_cols(batch)?;
    // Per-column format override is fixed for the whole column *within a
    // palette* — resolve both variants once instead of per cell in the row×col
    // loop below.
    let plain_cols: Vec<Option<&Format>> = (0..num_cols).map(|c| plain.col(c)).collect();
    let banded_cols: Vec<Option<&Format>> = match banded {
        Some(b) => (0..num_cols).map(|c| b.col(c)).collect(),
        None => Vec::new(),
    };
    let banding = layout.band_color.is_some();
    if layout.unfilterable.on() {
        mark_numbers(&cols, num_rows, &layout.unfilterable);
        mark_blanks(&cols, num_rows, &layout.unfilterable, layout.reps());
    }

    for row in 0..num_rows {
        let row_u32 = start_row + row as u32;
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
        let (pal, overrides) = match layout.row_format(row_u32) {
            Some(row_fmt) => {
                merged = pal.with_row_format(row_fmt);
                merged_cols = (0..num_cols).map(|c| merged.col(c)).collect::<Vec<_>>();
                (&merged, &merged_cols)
            }
            None => (pal, overrides),
        };
        // On a band row this carries the fill for cells that would otherwise
        // be written unformatted.
        let row_pal = pal;
        // A date takes its format from the column, which cannot carry a
        // band or a row's format, so on such a row it rides on the cell.
        let per_row_date = banding || layout.row_format(row_u32).is_some();

        for col_idx in 0..num_cols {
            let col_u16 = col_idx as u16;
            let col = &cols[col_idx];
            let column = &col.values;
            // An `index_columns` column takes the bold twin of the palette,
            // and its dates carry it, since the column's format is bold.
            let pal = row_pal.for_col(col_idx);
            let index_col = !std::ptr::eq(pal, row_pal);
            let own = if index_col {
                pal.col(col_idx)
            } else {
                overrides[col_idx]
            };
            let text_fmt = pal.text.as_ref();
            let per_cell_date = per_row_date || index_col;
            let col_override = own.or(text_fmt);

            // The column's format too, as the records path does.
            let Some(i) = col.at(row) else {
                write_string_opt(
                    worksheet,
                    row_u32,
                    col_u16,
                    layout.reps().na_text(),
                    col_override,
                )?;
                continue;
            };

            macro_rules! write_int {
                ($ty:ty) => {{
                    let val = column.as_primitive::<$ty>().value(i) as f64;
                    write_number_opt(worksheet, row_u32, col_u16, val, col_override)?;
                }};
            }
            // Only the 64-bit kinds can pass 2^53.
            macro_rules! write_wide_int {
                ($ty:ty) => {{
                    let val = column.as_primitive::<$ty>().value(i);
                    layout.big_ints.write(
                        worksheet,
                        row_u32,
                        col_u16,
                        i64::try_from(val).ok(),
                        || Ok(val.to_string()),
                        col_override,
                    )?;
                }};
            }
            // A url_columns entry turns text cells into links; anything that
            // is not a valid URL falls back to plain text.
            let url_col = url_cols.get(col_idx).copied().unwrap_or_default();
            let as_url = url_col.link;
            // The display text is another column of this same row; only a
            // string column can supply one, anything else shows the URL.
            let url_text = url_col.text_col.and_then(|ti| {
                let c = cols.get(ti)?;
                c.str_at(c.at(row)?)
            });
            macro_rules! write_str {
                ($val:expr) => {{
                    let val: &str = $val;
                    if as_url && !val.is_empty() {
                        crate::excel_write::write_url_or_text(
                            worksheet,
                            row_u32,
                            col_u16,
                            val,
                            own,
                            text_fmt.or(layout.row_format(row_u32)),
                            url_text,
                        )
                    } else {
                        write_string_opt(worksheet, row_u32, col_u16, val, col_override)
                    }
                    .map_err(|e| {
                        crate::errors::string_err(
                            e,
                            val,
                            crate::errors::Loc::Column(schema.field(col_idx).name()),
                        )
                    })?
                }};
            }

            match col.kind {
                ColKind::Int8 => write_int!(Int8Type),
                ColKind::Int16 => write_int!(Int16Type),
                ColKind::Int32 => write_int!(Int32Type),
                ColKind::Int64 => write_wide_int!(Int64Type),
                ColKind::UInt8 => write_int!(UInt8Type),
                ColKind::UInt16 => write_int!(UInt16Type),
                ColKind::UInt32 => write_int!(UInt32Type),
                ColKind::UInt64 => write_wide_int!(UInt64Type),
                ColKind::Float16 | ColKind::Float32 => {
                    let val = if matches!(col.kind, ColKind::Float16) {
                        column.as_primitive::<Float16Type>().value(i).to_f64()
                    } else {
                        column.as_primitive::<Float32Type>().value(i) as f64
                    };
                    write_num(
                        worksheet,
                        row_u32,
                        col_u16,
                        val,
                        own.or(pal.float.as_ref()),
                        layout.reps(),
                    )?;
                }
                ColKind::Float64 => {
                    let val = column.as_primitive::<Float64Type>().value(i);
                    write_num(
                        worksheet,
                        row_u32,
                        col_u16,
                        val,
                        own.or(pal.float.as_ref()),
                        layout.reps(),
                    )?;
                }
                ColKind::Decimal32(_)
                | ColKind::Decimal64(_)
                | ColKind::Decimal128(_)
                | ColKind::Decimal256(_) => {
                    let val = decimal_at(col, i)?.expect("decimal kind");
                    write_num(
                        worksheet,
                        row_u32,
                        col_u16,
                        val,
                        own.or(pal.float.as_ref()),
                        layout.reps(),
                    )?;
                }
                ColKind::Bool => {
                    let arr = column
                        .as_any()
                        .downcast_ref::<BooleanArray>()
                        .expect("Boolean dtype guarantees downcast");
                    write_bool_opt(worksheet, row_u32, col_u16, arr.value(i), col_override)?;
                }
                ColKind::Utf8 | ColKind::LargeUtf8 | ColKind::Utf8View => {
                    write_str!(col.str_at(i).expect("string kind"))
                }
                // With banding the shade has to ride on the cell: the datetime
                // column format set up front is fixed for every row.
                ColKind::Date32 => {
                    let days = column.as_primitive::<Date32Type>().value(i);
                    write_temporal(
                        worksheet,
                        row_u32,
                        col_u16,
                        days_to_excel_date(days as i64),
                        per_cell_date,
                        own.unwrap_or(&pal.datetime),
                        || out_of_range(schema.field(col_idx).name(), col, i),
                    )?;
                }
                ColKind::Date64 => {
                    let ms = column.as_primitive::<Date64Type>().value(i);
                    let (secs, nanos) = split_epoch(ms, 1_000);
                    write_temporal(
                        worksheet,
                        row_u32,
                        col_u16,
                        epoch_to_excel_datetime(secs, nanos),
                        per_cell_date,
                        own.unwrap_or(&pal.datetime),
                        || out_of_range(schema.field(col_idx).name(), col, i),
                    )?;
                }
                // An aware column never gets here: the xlsx writer turns it
                // into its local wall clock first (`_timezones.py`), or
                // refuses it.
                ColKind::Timestamp(unit, _) => {
                    let (secs, nanos) = timestamp_parts(column, unit, i);
                    write_temporal(
                        worksheet,
                        row_u32,
                        col_u16,
                        epoch_to_excel_datetime(secs, nanos),
                        per_cell_date,
                        own.unwrap_or(&pal.datetime),
                        || out_of_range(schema.field(col_idx).name(), col, i),
                    )?;
                }
                // No column format is set for times, so the format always
                // rides on the cell.
                ColKind::Time(unit) => {
                    let (h, m, s, ns) = time_parts(column, unit, i);
                    write_temporal(
                        worksheet,
                        row_u32,
                        col_u16,
                        crate::datetime::excel_time(h, m, s, ns),
                        true,
                        own.unwrap_or(&pal.time),
                        || out_of_range(schema.field(col_idx).name(), col, i),
                    )?;
                }
                ColKind::Null => unreachable!("`Col::at` is None for every Null row"),
            }
        }
        // Written inside the row loop: constant-memory mode flushes each row as
        // the next begins, so a pass afterwards would be ignored.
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

/// Emit an Arrow `RecordBatch` as CSV rows (no header — caller writes it).
/// Zero-copy over the Arrow buffers; only the output bytes are newly
/// allocated. `row_done` runs after each row, which is where the caller may
/// pass `output` on to the file.
pub fn write_arrow_batch_csv<F>(
    output: &mut Vec<u8>,
    batch: &RecordBatch,
    delim: u8,
    sanitize: bool,
    reps: crate::excel_write::NumReps<'_>,
    row_done: &mut F,
) -> PyResult<()>
where
    F: FnMut(&mut Vec<u8>) -> PyResult<()>,
{
    let num_rows = batch.num_rows();
    let schema = batch.schema();
    let cols = batch_cols(batch)?;

    for row in 0..num_rows {
        let row_start = output.len();
        for (col_idx, col) in cols.iter().enumerate() {
            if col_idx > 0 {
                output.push(delim);
            }
            let Some(i) = col.at(row) else {
                // The representations are the caller's own text, not data,
                // so the formula guard does not apply to them.
                if let Some(text) = reps.na {
                    crate::csv_text::write_csv_escaped_guarded(output, text, delim, false);
                }
                continue;
            };
            if !emit_arrow_cell_csv(output, col, i, delim, sanitize, reps)? {
                let value = expanded_iso(col, i).unwrap_or_else(|| "the value".to_string());
                return Err(crate::datetime::iso_range_err(
                    crate::errors::Loc::Column(schema.field(col_idx).name()),
                    &value,
                    " (Earlier versions wrote it as an empty field without an error.)",
                ));
            }
        }
        crate::csv_text::end_csv_row(output, row_start, cols.len());
        row_done(output)?;
    }
    Ok(())
}

/// Returns `Ok(false)`, writing nothing, for a date or timestamp whose year
/// is outside 0..=9999; the caller knows the column and raises.
fn emit_arrow_cell_csv(
    output: &mut Vec<u8>,
    col: &Col,
    i: usize,
    delim: u8,
    sanitize: bool,
    reps: crate::excel_write::NumReps<'_>,
) -> PyResult<bool> {
    let column = &col.values;

    macro_rules! emit_int {
        ($ty:ty) => {{
            // Each type in its own width: a u64 past i64::MAX cast to i64
            // would print negative.
            let val = column.as_primitive::<$ty>().value(i);
            let mut buf = itoa::Buffer::new();
            output.extend_from_slice(buf.format(val).as_bytes());
        }};
    }

    macro_rules! emit_float {
        ($val:expr) => {{
            let v = $val;
            if v.is_nan() || v.is_infinite() {
                // Without a representation the field stays empty, as it always
                // has — matching the Records path exactly.
                if let Some(text) = reps.text_for(v) {
                    crate::csv_text::write_csv_escaped_guarded(output, &text, delim, false);
                }
            } else {
                let mut buf = ryu::Buffer::new();
                output.extend_from_slice(buf.format(v).as_bytes());
            }
        }};
    }

    match col.kind {
        ColKind::Int8 => emit_int!(Int8Type),
        ColKind::Int16 => emit_int!(Int16Type),
        ColKind::Int32 => emit_int!(Int32Type),
        ColKind::Int64 => emit_int!(Int64Type),
        ColKind::UInt8 => emit_int!(UInt8Type),
        ColKind::UInt16 => emit_int!(UInt16Type),
        ColKind::UInt32 => emit_int!(UInt32Type),
        ColKind::UInt64 => emit_int!(UInt64Type),
        ColKind::Float16 => {
            let val = column.as_primitive::<Float16Type>().value(i).to_f64();
            emit_float!(val);
        }
        ColKind::Float32 => emit_float!(column.as_primitive::<Float32Type>().value(i) as f64),
        ColKind::Float64 => emit_float!(column.as_primitive::<Float64Type>().value(i)),
        // The exact digits: the scale is in the dtype, so no float comes
        // in between, and `1.10` stays `1.10`.
        ColKind::Decimal32(s) => {
            output.extend_from_slice(decimal_text::<Decimal32Type>(column, i, s).as_bytes())
        }
        ColKind::Decimal64(s) => {
            output.extend_from_slice(decimal_text::<Decimal64Type>(column, i, s).as_bytes())
        }
        ColKind::Decimal128(s) => {
            output.extend_from_slice(decimal_text::<Decimal128Type>(column, i, s).as_bytes())
        }
        ColKind::Decimal256(s) => {
            output.extend_from_slice(decimal_text::<Decimal256Type>(column, i, s).as_bytes())
        }
        ColKind::Bool => {
            let arr = column
                .as_any()
                .downcast_ref::<BooleanArray>()
                .expect("Boolean dtype guarantees downcast");
            output.extend_from_slice(if arr.value(i) { b"true" } else { b"false" });
        }
        ColKind::Utf8 | ColKind::LargeUtf8 | ColKind::Utf8View => {
            write_csv_escaped_guarded(output, col.str_at(i).expect("string kind"), delim, sanitize)
        }
        ColKind::Date32 => {
            let days = column.as_primitive::<Date32Type>().value(i);
            let Some((y, m, d)) = chrono_from_days(days as i64) else {
                return Ok(false);
            };
            crate::csv_text::write_iso_date(output, u32::from(y), u32::from(m), u32::from(d));
        }
        // A date64 is milliseconds, so it may hold a time of day; a whole day
        // is written as the date it is, as a date32 is.
        ColKind::Date64 => {
            let ms = column.as_primitive::<Date64Type>().value(i);
            if ms % 86_400_000 == 0 {
                let Some((y, m, d)) = chrono_from_days(ms / 86_400_000) else {
                    return Ok(false);
                };
                crate::csv_text::write_iso_date(output, u32::from(y), u32::from(m), u32::from(d));
            } else {
                let (secs, nanos) = split_epoch(ms, 1_000);
                return Ok(emit_timestamp_csv(output, secs, nanos, false));
            }
        }
        ColKind::Timestamp(unit, aware) => {
            let (secs, nanos) = timestamp_parts(column, unit, i);
            return Ok(emit_timestamp_csv(output, secs, nanos, aware));
        }
        ColKind::Time(unit) => {
            let (h, m, s, ns) = time_parts(column, unit, i);
            crate::csv_text::write_iso_time(output, h, m, s, ns);
        }
        ColKind::Null => unreachable!("`Col::at` is None for every Null row"),
    }
    Ok(true)
}

/// Split a count of `per_sec` ticks since the epoch into whole seconds and
/// nanoseconds. Floor division, so a moment before 1970 keeps a fraction in
/// `0..1s` instead of a negative one that would wrap to the wrong second.
fn split_epoch(ticks: i64, per_sec: i64) -> (i64, u32) {
    let nanos_per_tick = 1_000_000_000 / per_sec;
    (
        ticks.div_euclid(per_sec),
        (ticks.rem_euclid(per_sec) * nanos_per_tick) as u32,
    )
}

/// An Arrow timestamp as `(seconds since epoch, nanoseconds)`, whatever its
/// stored `TimeUnit`.
fn timestamp_parts(column: &ArrayRef, unit: TimeUnit, row: usize) -> (i64, u32) {
    match unit {
        TimeUnit::Second => (column.as_primitive::<TimestampSecondType>().value(row), 0),
        TimeUnit::Millisecond => split_epoch(
            column.as_primitive::<TimestampMillisecondType>().value(row),
            1_000,
        ),
        TimeUnit::Microsecond => split_epoch(
            column.as_primitive::<TimestampMicrosecondType>().value(row),
            1_000_000,
        ),
        TimeUnit::Nanosecond => split_epoch(
            column.as_primitive::<TimestampNanosecondType>().value(row),
            1_000_000_000,
        ),
    }
}

/// Decompose seconds since the epoch into civil `(year, month, day, hour,
/// minute, second)`. Returns `None` if the year is outside 0..=9999.
fn epoch_to_civil(secs: i64) -> Option<(u16, u8, u8, u32, u32, u32)> {
    let days = secs.div_euclid(86_400);
    let day_secs = secs.rem_euclid(86_400) as u32;
    let (year, month, day) = chrono_from_days(days)?;
    Some((
        year,
        month,
        day,
        day_secs / 3600,
        day_secs % 3600 / 60,
        day_secs % 60,
    ))
}

/// ISO-8601 with the fraction when there is one. An aware column's values are
/// UTC instants, so they are written in UTC and say so with `+00:00`: the text
/// then names the same instant the column holds. Writing the column's own
/// local time instead would take a timezone database.
///
/// Returns `false`, writing nothing, when the year is outside 0..=9999.
#[must_use]
fn emit_timestamp_csv(output: &mut Vec<u8>, secs: i64, nanos: u32, aware: bool) -> bool {
    let Some((y, m, d, hour, minute, second)) = epoch_to_civil(secs) else {
        return false;
    };
    crate::csv_text::write_iso_date(output, u32::from(y), u32::from(m), u32::from(d));
    output.push(b'T');
    crate::csv_text::write_iso_time(output, hour, minute, second, nanos);
    if aware {
        crate::csv_text::write_iso_offset(output, 0);
    }
    true
}

pub fn set_datetime_column_formats(
    worksheet: &mut Worksheet,
    batch: &RecordBatch,
    plain: &crate::format::RowPalette,
) -> PyResult<()> {
    for (col_idx, field) in batch.schema().fields().iter().enumerate() {
        // A dictionary column (a pandas categorical of dates) is written
        // as its values, so its format follows the value type too.
        let dt = match field.data_type() {
            DataType::Dictionary(_, value) => value.as_ref(),
            dt => dt,
        };
        if matches!(
            dt,
            DataType::Date32 | DataType::Date64 | DataType::Timestamp(_, _)
        ) {
            // Bold for an `index_columns` column, so a totals cell keeps both.
            worksheet
                .set_column_format(col_idx as u16, &plain.for_col(col_idx).datetime)
                .map_err(xlsx_err)?;
        }
    }
    Ok(())
}

fn days_to_excel_date(days_since_epoch: i64) -> Option<ExcelDateTime> {
    let (y, m, d) = chrono_from_days(days_since_epoch)?;
    crate::datetime::excel_ymd(y, m, d)
}

fn epoch_to_excel_datetime(secs: i64, nanos: u32) -> Option<ExcelDateTime> {
    let (year, month, day, hour, minute, second) = epoch_to_civil(secs)?;
    let whole = crate::datetime::excel_ymd(year, month, day)?
        .and_hms(hour as u16, minute as u8, second)
        .ok()?;
    Some(crate::datetime::with_subsecond(whole, nanos))
}

/// [`civil_from_days`], limited to the years 0..=9999 that a plain ISO-8601
/// date (and every writer here) can show.
fn chrono_from_days(days: i64) -> Option<(u16, u8, u8)> {
    let (y, m, d) = civil_from_days(days);
    if !(0..=9999).contains(&y) {
        return None;
    }
    Some((y as u16, m as u8, d as u8))
}

/// Howard Hinnant's civil_from_days — days since Unix epoch → (y, m, d), for
/// any year.
fn civil_from_days(days: i64) -> (i64, u32, u32) {
    let z = days + 719468;
    let era = if z >= 0 { z } else { z - 146096 } / 146097;
    let doe = (z - era * 146097) as u32;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let y = if m <= 2 { y + 1 } else { y };
    (y, m, d)
}

/// A date, datetime or timestamp cell as ISO-8601 text that also covers a
/// year outside 0..=9999, in the standard's expanded form (`+10500-03-04`).
/// For error messages: it names a value no writer here can store.
fn expanded_iso(col: &Col, idx: usize) -> Option<String> {
    let column = &col.values;
    let (secs, with_time) = match col.kind {
        ColKind::Date32 => (
            i64::from(column.as_primitive::<Date32Type>().value(idx)) * 86_400,
            false,
        ),
        ColKind::Date64 => (
            split_epoch(column.as_primitive::<Date64Type>().value(idx), 1_000).0,
            true,
        ),
        ColKind::Timestamp(unit, _) => (timestamp_parts(column, unit, idx).0, true),
        _ => return None,
    };
    let (y, m, d) = civil_from_days(secs.div_euclid(86_400));
    let year = match y {
        0..=9999 => format!("{y:04}"),
        y if y > 9999 => format!("+{y}"),
        y => format!("-{:04}", -y),
    };
    let mut text = format!("{year}-{m:02}-{d:02}");
    if with_time {
        let day_secs = secs.rem_euclid(86_400);
        text.push_str(&format!(
            "T{:02}:{:02}:{:02}",
            day_secs / 3600,
            day_secs % 3600 / 60,
            day_secs % 60
        ));
    }
    Some(text)
}
