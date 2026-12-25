//! Python and Excel dates and times: conversion to Excel serials, and the errors for dates a target cannot hold.

use pyo3::prelude::*;
use pyo3::types::{PyDate, PyDateAccess, PyDateTime, PyTime, PyTimeAccess};
use rust_xlsxwriter::ExcelDateTime;

use crate::errors::Loc;

/// Convert a Python `datetime` to `ExcelDateTime`, microseconds included.
///
/// `None` when Excel's calendar (1900-01-01 to 9999-12-31) cannot hold it.
/// The caller knows where the value came from, and builds the error with
/// [`calendar_err`]. A pandas `Timestamp` past 9999 is caught here too,
/// rather than written with the placeholder year its fields carry; see
/// [`true_year`].
///
/// An aware datetime keeps its wall-clock time and loses its offset: Excel has
/// no timezone, and the data-integrity guide says so.
#[inline]
pub fn py_datetime_to_excel(dt: &Bound<PyDateTime>) -> PyResult<Option<ExcelDateTime>> {
    let year = dt.get_year();
    // Inline pointer check first: nearly every value is a built-in datetime.
    if !is_builtin_date(dt.as_any()) && true_year(dt.as_any(), year)? != year {
        return Ok(None);
    }
    let Some(day) = excel_ymd(year as u16, dt.get_month(), dt.get_day()) else {
        return Ok(None);
    };
    // A `datetime` always has a valid time of day, so this cannot fail.
    let Ok(whole) = day.and_hms(dt.get_hour() as u16, dt.get_minute(), dt.get_second()) else {
        return Ok(None);
    };
    Ok(Some(with_subsecond(whole, dt.get_microsecond() * 1_000)))
}

/// Convert a Python `time` to an Excel time of day, microseconds included.
pub fn py_time_to_excel(t: &Bound<PyTime>) -> PyResult<ExcelDateTime> {
    excel_time(
        u32::from(t.get_hour()),
        u32::from(t.get_minute()),
        u32::from(t.get_second()),
        t.get_microsecond() * 1_000,
    )
    .ok_or_else(|| {
        PyErr::new::<pyo3::exceptions::PyValueError, _>(format!("Failed to create time: {t}"))
    })
}

/// Convert a Python `date` to `ExcelDateTime`; `None` outside Excel's
/// calendar, as for [`py_datetime_to_excel`].
#[inline]
pub fn py_date_to_excel(d: &Bound<PyDate>) -> PyResult<Option<ExcelDateTime>> {
    let year = d.get_year();
    if !is_builtin_date(d.as_any()) && true_year(d.as_any(), year)? != year {
        return Ok(None);
    }
    Ok(excel_ymd(year as u16, d.get_month(), d.get_day()))
}

/// A date in Excel's calendar, 1900-01-01 to 9999-12-31; `None` outside it.
/// The crate also takes 1899-12-31, its epoch, which Excel shows as
/// 1900-01-00.
#[inline]
pub fn excel_ymd(year: u16, month: u8, day: u8) -> Option<ExcelDateTime> {
    if year < 1900 {
        return None;
    }
    ExcelDateTime::from_ymd(year, month, day).ok()
}

/// Add a fraction of a second to `dt`.
///
/// `ExcelDateTime::and_hms` rejects seconds above 59.999, so a value such as
/// `59.9995` cannot go through it. Excel stores a datetime as a day count with
/// the time as the fraction, so adding to the serial keeps every digit the
/// float holds, about a microsecond at today's dates.
pub fn with_subsecond(dt: ExcelDateTime, nanos: u32) -> ExcelDateTime {
    if nanos == 0 {
        return dt;
    }
    let serial = dt.to_excel() + f64::from(nanos) / 1e9 / 86_400.0;
    ExcelDateTime::from_serial_datetime(serial).unwrap_or(dt)
}

/// An Excel time of day, keeping the fraction of a second.
///
/// The one place both writers turn a time into a cell: the Arrow `Time32` and
/// `Time64` columns and Python `datetime.time` values all come through here.
pub fn excel_time(hour: u32, minute: u32, second: u32, nanos: u32) -> Option<ExcelDateTime> {
    let base = ExcelDateTime::from_hms(hour as u16, minute as u8, second as f64).ok()?;
    Some(with_subsecond(base, nanos))
}

/// `true` for a built-in `date` or `datetime`, not a subclass: the values
/// whose C-level fields can be trusted as they are. See [`true_year`].
#[inline]
pub fn is_builtin_date(value: &Bound<'_, PyAny>) -> bool {
    // SAFETY: `value` is a live object, and the datetime C API is loaded:
    // the caller already holds it as a `PyDate` or `PyDateTime`, whose casts
    // load it. These are the C API's own exact-type macros, one pointer
    // comparison each.
    unsafe {
        pyo3::ffi::PyDateTime_CheckExact(value.as_ptr()) != 0
            || pyo3::ffi::PyDate_CheckExact(value.as_ptr()) != 0
    }
}

/// The year of a `date` or `datetime`, read so that it can be trusted.
///
/// The C-level fields are only reliable for the built-in types. A pandas
/// `Timestamp` with a non-nanosecond unit can hold a year past 9999, which a
/// `datetime` has no room for, and keeps a placeholder year in those fields:
/// `Timestamp("10500-03-04")` reads as 1970-03-04 there. Its `year` property
/// is correct, so a subclass is asked for it.
#[cold]
pub fn true_year(value: &Bound<'_, PyAny>, field_year: i32) -> PyResult<i32> {
    if is_builtin_date(value) {
        return Ok(field_year);
    }
    value.getattr(pyo3::intern!(value.py(), "year"))?.extract()
}

/// `true` for a date subclass whose C-level year is a placeholder: a pandas
/// `Timestamp` past 9999. See [`true_year`].
pub fn misread_year(value: &Bound<'_, PyAny>) -> bool {
    let field_year = if let Ok(dt) = value.cast::<PyDateTime>() {
        dt.get_year()
    } else if let Ok(d) = value.cast::<PyDate>() {
        d.get_year()
    } else {
        return false;
    };
    matches!(true_year(value, field_year), Ok(year) if year != field_year)
}

/// The note for a far-year `Timestamp` on the object paths, which used to be
/// written with the placeholder year from its C-level fields.
pub const WRONG_YEAR_NOTE: &str =
    " (Earlier versions wrote it with a wrong year without an error.)";

/// The error for a date Excel's calendar cannot hold. Every writer uses this
/// one sentence, so it reads the same whether the value came from a record or
/// a column; only `loc` and `note` differ. `note` says what earlier versions
/// did instead, where that was not an error.
pub fn calendar_err(loc: Loc<'_>, value: &str, note: &str) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
        "{loc}: {value} is outside Excel's calendar (1900-01-01 to 9999-12-31), so there \
         is no cell value for it. Convert the column to text to keep it.{note}"
    ))
}

/// [`calendar_err`] for a Python `date` or `datetime` that
/// [`py_datetime_to_excel`] or [`py_date_to_excel`] refused.
pub fn py_calendar_err(value: &Bound<'_, PyAny>, loc: Loc<'_>) -> PyErr {
    let note = if misread_year(value) {
        WRONG_YEAR_NOTE
    } else {
        ""
    };
    calendar_err(loc, &iso_text(value), note)
}

/// The error for a date CSV cannot write: a year outside 0..=9999, which a
/// plain ISO-8601 date has no digits for. CSV has no calendar floor, so 1850
/// is fine there; this is the only date CSV refuses. `note` says what earlier
/// versions did instead, where that differs from raising.
pub fn iso_range_err(loc: Loc<'_>, value: &str, note: &str) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
        "{loc}: {value} is outside the years 0 to 9999 that an ISO-8601 date can show, so \
         there is no CSV value for it. Convert the column to text to keep it.{note}"
    ))
}

/// Name where `value` came from in an error raised while writing it.
///
/// The CSV sinks are built per cell, and carrying a location in each cost
/// the records path about 10%, so the location is attached here, on the
/// error path only: the caller passes a closure that builds it. Any error
/// raised for a value whose year was misread is replaced by the full year
/// message, since what failed there (often inside pandas) names no place and
/// is about the wrong year anyway. Other errors are returned as they are.
pub fn located<'a>(err: PyErr, value: &Bound<'_, PyAny>, loc: impl FnOnce() -> Loc<'a>) -> PyErr {
    if !misread_year(value) {
        return err;
    }
    let loc = loc();
    // Already this message for this value: the UTC conversion builds it
    // from the converted value, which is the text to keep.
    if err
        .value(value.py())
        .to_string()
        .starts_with(&format!("{loc}: "))
    {
        return err;
    }
    iso_range_err(loc, &iso_text(value), WRONG_YEAR_NOTE)
}

/// `value.isoformat()`, for an error message.
///
/// A `Timestamp` outside the years 1 to 9999 needs care: pandas writes a
/// negative year with three digits, and for a zone such as `Asia/Jakarta`
/// both `isoformat()` and `str()` raise. The year is then padded to four
/// digits, as on the other paths, or the text is built from the fields.
pub fn iso_text(value: &Bound<'_, PyAny>) -> String {
    let text = value
        .call_method0("isoformat")
        .and_then(|t| t.extract::<String>())
        .or_else(|_| value.str().map(|s| s.to_string()))
        .unwrap_or_else(|_| fields_text(value).unwrap_or_else(|_| value.to_string()));
    // `-005-01-01…` to `-0005-01-01…`.
    match text.strip_prefix('-').and_then(|t| t.split_once('-')) {
        Some((year, rest)) if year.len() < 4 => format!("-{year:0>4}-{rest}"),
        _ => text,
    }
}

/// `YYYY-MM-DDTHH:MM:SS[.ffffff]`, then the zone's name, from the fields of a
/// `Timestamp` that cannot print itself.
#[cold]
fn fields_text(value: &Bound<'_, PyAny>) -> PyResult<String> {
    let get = |name: &str| -> PyResult<i64> { value.getattr(name)?.extract() };
    let year = get("year")?;
    let sign = if year < 0 { "-" } else { "" };
    let mut text = format!(
        "{sign}{:04}-{:02}-{:02}T{:02}:{:02}:{:02}",
        year.abs(),
        get("month")?,
        get("day")?,
        get("hour")?,
        get("minute")?,
        get("second")?,
    );
    let micros = get("microsecond")?;
    if micros != 0 {
        text.push_str(&format!(".{micros:06}"));
    }
    let tz = value.getattr("tzinfo")?;
    if !tz.is_none() {
        text.push_str(&format!(" {}", tz.str()?));
    }
    Ok(text)
}
