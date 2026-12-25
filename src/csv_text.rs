//! CSV text: field escaping, row endings, and ISO-8601 dates and times written as bytes.

/// `true` if `val` begins with a character a spreadsheet may interpret as a
/// formula: `= + - @`, or a tab or carriage return, which OWASP lists because
/// some apps strip them and read what follows.
fn needs_formula_guard(val: &str) -> bool {
    matches!(
        val.as_bytes().first(),
        Some(b'=' | b'+' | b'-' | b'@' | b'\t' | b'\r')
    )
}

/// RFC-4180 escape with optional formula-injection guard. A field holding
/// `delim`, a quote or a line break is quoted. When `guard` is set and `val`
/// starts with a formula trigger, a leading `'` is emitted so spreadsheet
/// apps treat the cell as text instead of a formula. The guard byte is placed
/// inside the quotes when the field is quoted.
pub fn write_csv_escaped_guarded(output: &mut Vec<u8>, val: &str, delim: u8, guard: bool) {
    let prefix = guard && needs_formula_guard(val);
    // The guard's `'` counts too, should it be the delimiter.
    if (prefix && delim == b'\'')
        || val
            .bytes()
            .any(|b| b == delim || b == b'\n' || b == b'\r' || b == b'"')
    {
        output.push(b'"');
        if prefix {
            output.push(b'\'');
        }
        for b in val.bytes() {
            if b == b'"' {
                output.push(b'"');
            }
            output.push(b);
        }
        output.push(b'"');
    } else {
        if prefix {
            output.push(b'\'');
        }
        output.extend_from_slice(val.as_bytes());
    }
}

/// End the CSV row that began at `row_start`. A one-column row whose field
/// is empty would otherwise be a blank line, which readers skip, so it is
/// written as `""`. A row of more columns always holds a delimiter, so for
/// it the check is one failed comparison.
#[inline]
pub fn end_csv_row(output: &mut Vec<u8>, row_start: usize, ncols: usize) {
    if output.len() == row_start && ncols == 1 {
        output.extend_from_slice(b"\"\"");
    }
    output.push(b'\n');
}

/// Append `value` as exactly `width` decimal digits, zero-padded.
///
/// Dates and times are written once per cell, and `write!` with a format
/// string dominated their cost: on 200k rows with one datetime column,
/// writing digits directly made both CSV paths about a third faster. Every
/// caller passes a value that fits its width.
#[inline]
fn push_digits(output: &mut Vec<u8>, mut value: u32, width: usize) {
    let mut buf = [b'0'; 9];
    for slot in buf[..width].iter_mut().rev() {
        *slot = b'0' + (value % 10) as u8;
        value /= 10;
    }
    output.extend_from_slice(&buf[..width]);
}

/// Append an ISO-8601 date, `YYYY-MM-DD`. The year must be 0..=9999, which
/// both Python's `date` and the Arrow path guarantee.
#[inline]
pub fn write_iso_date(output: &mut Vec<u8>, year: u32, month: u32, day: u32) {
    push_digits(output, year, 4);
    output.push(b'-');
    push_digits(output, month, 2);
    output.push(b'-');
    push_digits(output, day, 2);
}

/// Append `.ffffff` (or `.fffffffff` when the value has sub-microsecond
/// digits) to an ISO-8601 time. Whole seconds get no fraction, which is what
/// Python's `isoformat()` does too.
#[inline]
pub fn write_iso_fraction(output: &mut Vec<u8>, nanos: u32) {
    if nanos == 0 {
        return;
    }
    output.push(b'.');
    if nanos.is_multiple_of(1_000) {
        push_digits(output, nanos / 1_000, 6);
    } else {
        push_digits(output, nanos, 9);
    }
}

/// Append an ISO-8601 time of day, `HH:MM:SS` plus any fraction.
#[inline]
pub fn write_iso_time(output: &mut Vec<u8>, hour: u32, minute: u32, second: u32, nanos: u32) {
    push_digits(output, hour, 2);
    output.push(b':');
    push_digits(output, minute, 2);
    output.push(b':');
    push_digits(output, second, 2);
    write_iso_fraction(output, nanos);
}

/// Append a UTC offset given in seconds: `+HH:MM`, or `+HH:MM:SS` when it
/// has seconds, as Python's `isoformat()` writes it. UTC is `+00:00`.
pub fn write_iso_offset(output: &mut Vec<u8>, offset_secs: i64) {
    output.push(if offset_secs < 0 { b'-' } else { b'+' });
    // Python limits an offset to under a day, so this fits in two digits.
    let abs = (offset_secs.unsigned_abs() % 86_400) as u32;
    push_digits(output, abs / 3600, 2);
    output.push(b':');
    push_digits(output, abs % 3600 / 60, 2);
    if !abs.is_multiple_of(60) {
        output.push(b':');
        push_digits(output, abs % 60, 2);
    }
}

/// The width a float was stored at before it was widened to `f64`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum FloatWidth {
    Double,
    Single,
    Half,
}

/// The value with the fewest decimal digits that is still `val` at `width`.
///
/// Widened to `f64`, `0.1f32` is `0.10000000149011612`: Excel would show
/// those digits, and CSV would print them. NaN and the infinities come back
/// as they are.
pub fn shortest(val: f64, width: FloatWidth) -> f64 {
    if !val.is_finite() {
        return val;
    }
    match width {
        FloatWidth::Double => val,
        FloatWidth::Single => ryu::Buffer::new().format(val as f32).parse().unwrap_or(val),
        FloatWidth::Half => {
            type F16 = <arrow_array::types::Float16Type as arrow_array::ArrowPrimitiveType>::Native;
            let target = F16::from_f64(val);
            // A half float needs at most five significant digits.
            (0..5)
                .filter_map(|digits| format!("{val:.digits$e}").parse::<f64>().ok())
                .find(|&short| F16::from_f64(short) == target)
                .unwrap_or(val)
        }
    }
}

/// Append a float as its shortest round-trip text at `width`; see
/// [`shortest`]. NaN and the infinities take `reps`, or leave the field
/// empty.
pub fn write_csv_float(
    output: &mut Vec<u8>,
    val: f64,
    width: FloatWidth,
    delim: u8,
    reps: crate::excel_write::NumReps<'_>,
) {
    if !val.is_finite() {
        // The representations are the caller's own text, not data, so the
        // formula guard does not apply to them.
        if let Some(text) = reps.text_for(val) {
            write_csv_escaped_guarded(output, &text, delim, false);
        }
        return;
    }
    let mut buf = ryu::Buffer::new();
    let text = match width {
        FloatWidth::Double => buf.format(val),
        FloatWidth::Single => buf.format(val as f32),
        // Within the digits an `f32` prints, so its text is the short one.
        FloatWidth::Half => buf.format(shortest(val, width) as f32),
    };
    output.extend_from_slice(text.as_bytes());
}

/// The width of a numpy `float32` or `float16` scalar, which the cascade
/// writes through its `f64`. The raw `tp_name` costs no string object.
pub fn numpy_float_width(value: &pyo3::Bound<'_, pyo3::PyAny>) -> FloatWidth {
    match unsafe { std::ffi::CStr::from_ptr((*pyo3::ffi::Py_TYPE(value.as_ptr())).tp_name) }
        .to_bytes()
    {
        b"numpy.float32" => FloatWidth::Single,
        b"numpy.float16" => FloatWidth::Half,
        _ => FloatWidth::Double,
    }
}
