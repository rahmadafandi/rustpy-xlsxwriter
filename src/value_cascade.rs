//! Shared Python-value type cascade for the Records paths (Excel and CSV).
//!
//! The detection order is defined exactly once here. Each output target
//! (worksheet cell vs CSV byte buffer) implements [`CellWriter`]; the generic
//! [`classify_and_write`] and [`try_cached`] drive both. This replaces the
//! four hand-kept-in-sync copies the cascade used to live in.

use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::{
    PyBool, PyByteArray, PyBytes, PyComplex, PyDate, PyDateAccess, PyDateTime, PyDelta, PyFloat,
    PyInt, PyString, PyTime, PyType,
};

use crate::arrow_writer::{CONVERT_ADVICE, DURATION_ADVICE};
use crate::datetime::is_builtin_date;
use crate::errors::Loc;

/// A sink for one Python scalar. Implementors encode the per-target action for
/// each detected type (formatting, escaping, etc.); the cascade itself only
/// decides which method to call.
pub trait CellWriter {
    fn write_none(&mut self) -> PyResult<()>;
    fn write_str(&mut self, s: &str) -> PyResult<()>;
    fn write_bool(&mut self, b: bool) -> PyResult<()>;
    fn write_float(&mut self, f: f64) -> PyResult<()>;
    fn write_int(&mut self, i: &Bound<'_, PyInt>) -> PyResult<()>;
    fn write_datetime(&mut self, dt: &Bound<'_, PyDateTime>) -> PyResult<()>;
    fn write_date(&mut self, d: &Bound<'_, PyDate>) -> PyResult<()>;
    fn write_time(&mut self, t: &Bound<'_, PyTime>) -> PyResult<()>;
    /// A `decimal.Decimal`. Excel can only hold its nearest float; CSV can
    /// carry the exact digits.
    fn write_decimal(&mut self, d: &Bound<'_, PyAny>) -> PyResult<()>;
    /// Styled text. Only a sheet can show the styles; elsewhere it is its
    /// plain text.
    fn write_rich(&mut self, r: &crate::rich_text::RichText) -> PyResult<()> {
        self.write_str(&r.plain())
    }
    /// Where the value came from, for an error. Only a sink that knows says.
    fn loc(&self) -> Loc<'_> {
        Loc::Unknown
    }
    /// The error for a numpy `datetime64` past what a Python `datetime`
    /// holds, `value` as text. A sheet names Excel's calendar instead.
    #[cold]
    #[inline(never)]
    fn date_range_err(&self, value: &str) -> PyErr {
        crate::options::value_err(format!(
            "{}: {value} is outside the years 1 to 9999 a record's date can hold, so it \
             cannot be written. Convert the column to text to keep it.",
            self.loc()
        ))
    }
}

/// `pd.NaT` passes as a `datetime` but has no date to write. It is built as
/// `datetime(1, 1, 1)`, so only a subclass value in year 1 pays for the type
/// lookup. The cast comes first: it loads the datetime C API that
/// [`is_builtin_date`] reads.
#[inline]
pub fn is_nat(value: &Bound<'_, PyAny>) -> PyResult<bool> {
    Ok(value.cast::<PyDate>().is_ok_and(|d| d.get_year() == 1)
        && !is_builtin_date(value)
        && is_pandas_missing(value)?)
}

/// The error for a value that has no cell to go in, worded as the Arrow
/// writer words the column type.
#[cold]
pub fn unwritable(loc: Loc<'_>, value: &Bound<'_, PyAny>, what: &str, advice: &str) -> PyErr {
    crate::options::value_err(format!(
        "{loc}: {} is {what}, which cannot be written. {advice}",
        value.repr().map_or_else(|_| "?".into(), |r| r.to_string()),
    ))
}

/// The values no other check claimed, before they would become their `str()`:
/// `pd.NA`, numpy's datetimes, and the types the Arrow writer refuses as a
/// column. `Ok(None)` leaves the value to the `str()` fallback.
#[cold]
fn write_leftover<W: CellWriter>(value: &Bound<'_, PyAny>, w: &mut W) -> PyResult<Option<ColType>> {
    let refuse = |w: &W, what: &str, advice: &str| unwritable(w.loc(), value, what, advice);
    if value.cast::<PyDelta>().is_ok() {
        return Err(refuse(w, "a duration", DURATION_ADVICE));
    }
    if value.cast::<PyBytes>().is_ok()
        || value.cast::<PyByteArray>().is_ok()
        || value.cast::<pyo3::types::PyMemoryView>().is_ok()
    {
        return Err(refuse(w, "binary data", CONVERT_ADVICE));
    }
    let ty = value.get_type();
    match &*ty.name()?.to_cow()? {
        "NAType" => {
            w.write_none()?;
            Ok(Some(ColType::Unknown))
        }
        "timedelta64" => Err(refuse(w, "a duration", DURATION_ADVICE)),
        "datetime64" => match datetime64_item(value)? {
            Some(item) => {
                let item = nanosecond_timestamp(value).unwrap_or(item);
                classify_and_write(&item, w).map(Some)
            }
            None => Err(w.date_range_err(&value.to_string())),
        },
        // Before the `str()` fallback, which would write its repr.
        _ => {
            refuse_nested(value, w.loc())?;
            Ok(None)
        }
    }
}

/// A `datetime64[ns]` with nanoseconds past the microsecond, as a pandas
/// `Timestamp`, which keeps them where a `datetime` cannot; `None` when there
/// are none, or pandas is not installed, and the `datetime` is exact enough.
#[cold]
#[inline(never)]
fn nanosecond_timestamp<'py>(value: &Bound<'py, PyAny>) -> Option<Bound<'py, PyAny>> {
    let py = value.py();
    let dtype = value.getattr(pyo3::intern!(py, "dtype")).ok()?.str().ok()?;
    if dtype.to_str().ok()? != "datetime64[ns]" {
        return None;
    }
    let ns: i64 = value
        .call_method1("astype", ("int64",))
        .ok()?
        .extract()
        .ok()?;
    if ns.rem_euclid(1_000) == 0 {
        return None;
    }
    py.import("pandas")
        .ok()?
        .getattr("Timestamp")
        .ok()?
        .call1((value,))
        .ok()
}

/// A numpy `datetime64` scalar as a `datetime`, or `None` (the Python value)
/// for NaT. `Ok(None)` when its year is outside 1 to 9999.
///
/// The year is read first in the value's own unit: the cast to microseconds
/// that a `datetime` needs overflows silently past about 292,000 years and
/// wraps back into range. Coarsening to years never overflows, except that
/// numpy has no years-to-unit factor for `ps`, `fs` and `as`; those units
/// reach only days around 1970, so they skip the check.
#[cold]
#[inline(never)]
pub fn datetime64_item<'py>(value: &Bound<'py, PyAny>) -> PyResult<Option<Bound<'py, PyAny>>> {
    match value.call_method1("astype", ("datetime64[Y]",)) {
        Ok(year) => {
            let year = year.call_method0("item")?;
            // `item()` gives a `date` for a year it can hold and an int otherwise.
            if !year.is_none() && year.cast::<PyDate>().is_err() {
                return Ok(None);
            }
        }
        Err(e) if e.is_instance_of::<pyo3::exceptions::PyOverflowError>(value.py()) => {}
        Err(e) => return Err(e),
    }
    let item = value
        .call_method1("astype", ("datetime64[us]",))?
        .call_method0("item")?;
    Ok((item.is_none() || item.cast::<PyDateTime>().is_ok()).then_some(item))
}

/// Refuse a list, tuple, dict, set or array value, as the Arrow writer
/// refuses a list, struct or map column. A DataFrame takes the column-by-column
/// fallback when its Arrow export fails, and there such a value would become
/// its `str()`.
pub fn refuse_nested(item: &Bound<'_, PyAny>, loc: Loc<'_>) -> PyResult<()> {
    use pyo3::types::{PyDict, PyFrozenSet, PyList, PySet, PyTuple};
    let what = if item.cast::<PyList>().is_ok() {
        "a list"
    } else if item.cast::<PyTuple>().is_ok() {
        "a tuple"
    } else if item.cast::<PyDict>().is_ok() {
        "a dict"
    } else if item.cast::<PySet>().is_ok() || item.cast::<PyFrozenSet>().is_ok() {
        "a set"
    } else if item.cast::<pyo3::types::PyMemoryView>().is_ok() {
        "binary data"
    } else if is_ndarray(item)? {
        "an array"
    } else {
        return Ok(());
    };
    Err(unwritable(loc, item, what, CONVERT_ADVICE))
}

/// `true` for a numpy array of one or more dimensions. The type is looked up
/// once per process, and is absent without numpy. (Not the C buffer check:
/// PyPy has none.)
fn is_ndarray(item: &Bound<'_, PyAny>) -> PyResult<bool> {
    static NDARRAY: PyOnceLock<Option<Py<PyType>>> = PyOnceLock::new();
    let py = item.py();
    let ndarray = NDARRAY.get_or_init(py, || {
        py.import("numpy")
            .and_then(|np| np.getattr("ndarray"))
            .and_then(|t| Ok(t.cast_into::<PyType>()?.unbind()))
            .ok()
    });
    let Some(ndarray) = ndarray else {
        return Ok(false);
    };
    Ok(item.is_instance(ndarray.bind(py))?
        && item
            .getattr(pyo3::intern!(py, "ndim"))
            .and_then(|n| n.extract::<usize>())
            .is_ok_and(|n| n >= 1))
}

/// `true` for a `decimal.Decimal`. The type is looked up once per process.
fn is_decimal(value: &Bound<'_, PyAny>) -> PyResult<bool> {
    static DECIMAL: PyOnceLock<Py<PyType>> = PyOnceLock::new();
    let decimal = DECIMAL.import(value.py(), "decimal", "Decimal")?;
    value.is_instance(decimal)
}

/// Full type cascade. Returns the detected [`ColType`] so callers can cache it
/// for the first-row fast path. Order is significant:
/// - `bool` before `int` (Python `bool` is a subclass of `int`),
/// - native casts before numpy-scalar `extract` fallbacks.
pub fn classify_and_write<W: CellWriter>(value: &Bound<'_, PyAny>, w: &mut W) -> PyResult<ColType> {
    if value.is_none() {
        w.write_none()?;
        return Ok(ColType::Unknown);
    }
    if let Ok(s) = value.cast::<PyString>() {
        w.write_str(s.to_str()?)?;
        return Ok(ColType::String);
    }
    // Bool BEFORE Int (Python bool is a subclass of int).
    if let Ok(b) = value.cast::<PyBool>() {
        w.write_bool(b.is_true())?;
        return Ok(ColType::Bool);
    }
    if let Ok(f) = value.cast::<PyFloat>() {
        w.write_float(f.value())?;
        return Ok(ColType::Float);
    }
    if let Ok(i) = value.cast::<PyInt>() {
        w.write_int(i)?;
        return Ok(ColType::Int);
    }
    if let Ok(dt) = value.cast::<PyDateTime>() {
        if is_nat(value)? {
            w.write_none()?;
            return Ok(ColType::Unknown);
        }
        w.write_datetime(dt)?;
        return Ok(ColType::DateTime);
    }
    // Date AFTER DateTime (datetime is a subclass of date).
    if let Ok(d) = value.cast::<PyDate>() {
        w.write_date(d)?;
        return Ok(ColType::Date);
    }
    // `time` is not related to `date` or `datetime`, so its place among the
    // temporal checks does not matter. It must come before the `str()`
    // fallback at the end, which used to turn it into text.
    if let Ok(t) = value.cast::<PyTime>() {
        w.write_time(t)?;
        return Ok(ColType::Time);
    }
    // Before the numpy fallbacks: a Decimal converts to f64 through
    // `__float__`, which used to catch it and drop its exact digits.
    if is_decimal(value)? {
        w.write_decimal(value)?;
        return Ok(ColType::Decimal);
    }
    // Unknown rather than String: the cached fast path for a text column
    // would miss on every RichText anyway.
    if let Ok(r) = value.cast::<crate::rich_text::RichText>() {
        w.write_rich(r.get())?;
        return Ok(ColType::Unknown);
    }
    // numpy scalar fallback: bool before f64 (numpy.bool_ extracts as f64 too).
    if let Ok(val) = value.extract::<bool>() {
        w.write_bool(val)?;
        return Ok(ColType::Bool);
    }
    // A numpy integer, through `__index__`, before the f64 fallback would
    // round one past 2^53. The slot check keeps the lookup off most other
    // fallback values; an ndarray has the slot but raises for a float one,
    // so a failure falls through to f64.
    if unsafe { pyo3::ffi::PyIndex_Check(value.as_ptr()) } != 0 {
        if let Some(i) = value
            .call_method0("__index__")
            .ok()
            .and_then(|v| v.cast_into::<PyInt>().ok())
        {
            w.write_int(&i)?;
            return Ok(ColType::Int);
        }
    }
    // Values numpy gives a `__float__` the f64 fallback must not reach:
    // `float()` of a complex is its real part, with only a warning, and of an
    // ns-unit datetime64/timedelta64 is its raw count. numpy's `complex128`
    // is a `complex` and its datetime scalars are known by type name. Other
    // complex scalars and 0-d arrays are told apart by their dtype, and only
    // they have `__complex__`, which keeps that lookup off a numpy float.
    let kind = if value.cast::<PyComplex>().is_ok() {
        Some('c')
    } else if matches!(
        // The raw `tp_name` costs no string object, unlike `type.__name__`.
        unsafe { std::ffi::CStr::from_ptr((*pyo3::ffi::Py_TYPE(value.as_ptr())).tp_name) }
            .to_bytes(),
        b"numpy.datetime64" | b"numpy.timedelta64"
    ) {
        Some('M')
    } else if value
        .hasattr(pyo3::intern!(value.py(), "__complex__"))
        .unwrap_or(false)
    {
        // An array of one value would pass the f64 fallback below.
        refuse_nested(value, w.loc())?;
        numpy_kind(value)
    } else {
        None
    };
    match kind {
        Some('c') => {
            return Err(unwritable(
                w.loc(),
                value,
                "a complex number",
                CONVERT_ADVICE,
            ))
        }
        // `[()]` turns a 0-d array into the scalar `write_leftover` knows.
        Some('M' | 'm') => {
            if let Some(t) = write_leftover(&value.get_item(())?, w)? {
                return Ok(t);
            }
        }
        _ => {}
    }
    if let Ok(val) = value.extract::<f64>() {
        // A numpy float32/float16 keeps its short decimal, as a DataFrame
        // column of that type does.
        let val = crate::csv_text::shortest(val, crate::csv_text::numpy_float_width(value));
        w.write_float(val)?;
        return Ok(ColType::Float);
    }
    if let Some(t) = write_leftover(value, w)? {
        return Ok(t);
    }
    w.write_str(&value.to_string())?;
    Ok(ColType::String)
}

/// The `dtype.kind` of a numpy scalar or array; `None` for anything else.
pub fn numpy_kind(value: &Bound<'_, PyAny>) -> Option<char> {
    let py = value.py();
    let kind = value
        .getattr(pyo3::intern!(py, "dtype"))
        .and_then(|d| d.getattr(pyo3::intern!(py, "kind")))
        .ok()?;
    kind.cast::<PyString>().ok()?.to_str().ok()?.chars().next()
}

/// Fast path using a cached [`ColType`]. Returns `true` if the value matched
/// the cached type and was written; `false` to fall back to
/// [`classify_and_write`].
pub fn try_cached<W: CellWriter>(
    value: &Bound<'_, PyAny>,
    cached: ColType,
    w: &mut W,
) -> PyResult<bool> {
    if value.is_none() {
        w.write_none()?;
        return Ok(true);
    }
    match cached {
        ColType::String => {
            if let Ok(s) = value.cast::<PyString>() {
                w.write_str(s.to_str()?)?;
                return Ok(true);
            }
        }
        ColType::Bool => {
            if let Ok(b) = value.cast::<PyBool>() {
                w.write_bool(b.is_true())?;
                return Ok(true);
            }
        }
        ColType::Float => {
            if let Ok(f) = value.cast::<PyFloat>() {
                w.write_float(f.value())?;
                return Ok(true);
            }
        }
        ColType::Int => {
            // Python bool is a subclass of int and casts to PyInt, so a bool
            // landing in an Int-cached column must miss here and fall back to
            // the cascade (which checks Bool first) — else `True` → `1`.
            if value.cast::<PyBool>().is_err() {
                if let Ok(i) = value.cast::<PyInt>() {
                    w.write_int(i)?;
                    return Ok(true);
                }
            }
        }
        ColType::DateTime => {
            if let Ok(dt) = value.cast::<PyDateTime>() {
                if is_nat(value)? {
                    return Ok(false);
                }
                w.write_datetime(dt)?;
                return Ok(true);
            }
        }
        ColType::Date => {
            // A datetime (and a `Timestamp`) is a subclass of date and must
            // miss here, else its time is dropped and a far-year Timestamp's
            // placeholder year is written. `NaT` is a datetime too.
            if let Ok(d) = value.cast::<PyDate>() {
                if value.cast::<PyDateTime>().is_ok() {
                    return Ok(false);
                }
                w.write_date(d)?;
                return Ok(true);
            }
        }
        ColType::Time => {
            if let Ok(t) = value.cast::<PyTime>() {
                w.write_time(t)?;
                return Ok(true);
            }
        }
        ColType::Decimal => {
            if is_decimal(value)? {
                w.write_decimal(value)?;
                return Ok(true);
            }
        }
        ColType::Unknown => {}
    }
    Ok(false)
}

/// Column type used for first-row caching in Records path and
/// as the return tag from [`classify_and_write`].
#[repr(u8)]
#[derive(Copy, Clone, PartialEq, Eq, Default, Debug)]
pub enum ColType {
    #[default]
    Unknown = 0,
    String = 1,
    Float = 2,
    Bool = 3,
    Int = 4,
    DateTime = 5,
    Date = 6,
    Time = 7,
    Decimal = 8,
}

/// pandas' missing markers, `pd.NA` and `pd.NaT`, matched by type name so
/// pandas is never imported.
pub fn is_pandas_missing(value: &Bound<'_, PyAny>) -> PyResult<bool> {
    let ty = value.get_type();
    Ok(matches!(&*ty.name()?.to_cow()?, "NAType" | "NaTType"))
}

/// A position, key and value from [`RecordItems`].
pub type RecordItem<'py> = (usize, Bound<'py, PyAny>, Bound<'py, PyAny>);

/// A record's items in order with their positions, as
/// `dict.iter().enumerate()` gives them, but a dict that changes while its
/// row is written (a value's `__str__` or `__float__` can do that) is a
/// `RuntimeError`, as Python raises, rather than a panic.
pub struct RecordItems<'py> {
    dict: Bound<'py, pyo3::types::PyDict>,
    record: usize,
    pos: pyo3::ffi::Py_ssize_t,
    len: pyo3::ffi::Py_ssize_t,
    left: pyo3::ffi::Py_ssize_t,
}

impl<'py> RecordItems<'py> {
    pub fn new(dict: &Bound<'py, pyo3::types::PyDict>, record: usize) -> Self {
        let len = dict.len() as pyo3::ffi::Py_ssize_t;
        RecordItems {
            dict: dict.clone(),
            record,
            pos: 0,
            len,
            left: len,
        }
    }

    #[allow(clippy::should_implement_trait)]
    pub fn next(&mut self) -> PyResult<Option<RecordItem<'py>>> {
        let py = self.dict.py();
        let dict = self.dict.as_ptr();
        let (pos, len, left) = (&mut self.pos, self.len, self.left);
        // `PyDict_Next` stays memory-safe on a dict that changes, so the
        // size is compared once, at the end, not on every cell: that check
        // cost the records path about 4% of a CSV write.
        let step = pyo3::sync::critical_section::with_critical_section(self.dict.as_any(), || {
            let (mut key, mut value) = (std::ptr::null_mut(), std::ptr::null_mut());
            if unsafe { pyo3::ffi::PyDict_Next(dict, pos, &mut key, &mut value) } == 0 {
                if unsafe { pyo3::ffi::PyDict_Size(dict) } != len {
                    return Err("size");
                }
                return Ok(None);
            }
            // More items than it had: one was added, or, at the same size,
            // a key was swapped.
            if left == 0 {
                let grown = unsafe { pyo3::ffi::PyDict_Size(dict) } != len;
                return Err(if grown { "size" } else { "keys" });
            }
            // Owned before the lock is let go: another thread could drop them.
            Ok(Some(unsafe {
                (
                    Bound::from_borrowed_ptr(py, key),
                    Bound::from_borrowed_ptr(py, value),
                )
            }))
        });
        match step {
            Ok(Some((key, value))) => {
                self.left -= 1;
                Ok(Some(((self.len - self.left - 1) as usize, key, value)))
            }
            Ok(None) if self.left == 0 => Ok(None),
            Ok(None) | Err("keys") => Err(self.changed("keys changed")),
            Err(_) => Err(self.changed("changed size")),
        }
    }

    #[cold]
    fn changed(&self, how: &str) -> PyErr {
        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
            "record {}: the dict {how} while it was written",
            self.record
        ))
    }
}
