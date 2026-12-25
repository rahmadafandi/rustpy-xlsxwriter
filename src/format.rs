use pyo3::prelude::*;
use pyo3::types::{PyDict, PyList, PyTuple};
use rust_xlsxwriter::{
    Color, FontScheme, Format as XlsxFormat, FormatAlign, FormatBorder, FormatDiagonalBorder,
    FormatPattern, FormatScript, FormatUnderline,
};

use crate::errors::warn_py;

/// Parse a color string: `#RRGGBB` / `RRGGBB` hex, or a common color name.
pub fn parse_color(s: &str) -> PyResult<Color> {
    let t = s.trim();
    let named = match t.to_ascii_lowercase().as_str() {
        "black" => Some(Color::Black),
        "blue" => Some(Color::Blue),
        "brown" => Some(Color::Brown),
        "cyan" => Some(Color::Cyan),
        "gray" | "grey" => Some(Color::Gray),
        "green" => Some(Color::Green),
        "lime" => Some(Color::Lime),
        "magenta" => Some(Color::Magenta),
        "navy" => Some(Color::Navy),
        "orange" => Some(Color::Orange),
        "pink" => Some(Color::Pink),
        "purple" => Some(Color::Purple),
        "red" => Some(Color::Red),
        "silver" => Some(Color::Silver),
        "white" => Some(Color::White),
        "yellow" => Some(Color::Yellow),
        "automatic" => Some(Color::Automatic),
        _ => None,
    };
    if let Some(c) = named {
        return Ok(c);
    }
    let hex = t.strip_prefix('#').unwrap_or(t);
    if hex.len() == 6 {
        if let Ok(rgb) = u32::from_str_radix(hex, 16) {
            return Ok(Color::RGB(rgb));
        }
    }
    Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
        "invalid color '{s}' (expected '#RRGGBB', 'RRGGBB', or a color name)"
    )))
}

fn parse_align(s: &str) -> PyResult<FormatAlign> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "general" => FormatAlign::General,
        "left" => FormatAlign::Left,
        "center" => FormatAlign::Center,
        "right" => FormatAlign::Right,
        "fill" => FormatAlign::Fill,
        "justify" => FormatAlign::Justify,
        "center_across" => FormatAlign::CenterAcross,
        "distributed" => FormatAlign::Distributed,
        "top" => FormatAlign::Top,
        "bottom" => FormatAlign::Bottom,
        "vcenter" | "vertical_center" => FormatAlign::VerticalCenter,
        "vjustify" | "vertical_justify" => FormatAlign::VerticalJustify,
        "vdistributed" | "vertical_distributed" => FormatAlign::VerticalDistributed,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "invalid align '{other}' (valid: general, left, center, right, fill, \
                 justify, center_across, distributed, top, bottom, vcenter, vjustify, \
                 vdistributed; also: vertical_center, vertical_justify, vertical_distributed)"
            )))
        }
    })
}

fn parse_border(s: &str) -> PyResult<FormatBorder> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "none" => FormatBorder::None,
        "thin" => FormatBorder::Thin,
        "medium" => FormatBorder::Medium,
        "dashed" => FormatBorder::Dashed,
        "dotted" => FormatBorder::Dotted,
        "thick" => FormatBorder::Thick,
        "double" => FormatBorder::Double,
        "hair" => FormatBorder::Hair,
        "medium_dashed" => FormatBorder::MediumDashed,
        "dash_dot" => FormatBorder::DashDot,
        "medium_dash_dot" => FormatBorder::MediumDashDot,
        "dash_dot_dot" => FormatBorder::DashDotDot,
        "medium_dash_dot_dot" => FormatBorder::MediumDashDotDot,
        "slant_dash_dot" => FormatBorder::SlantDashDot,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "invalid border '{other}' (valid: none, thin, medium, dashed, dotted, \
                 thick, double, hair, medium_dashed, dash_dot, medium_dash_dot, \
                 dash_dot_dot, medium_dash_dot_dot, slant_dash_dot)"
            )))
        }
    })
}

fn parse_pattern(s: &str) -> PyResult<FormatPattern> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "none" => FormatPattern::None,
        "solid" => FormatPattern::Solid,
        "medium_gray" => FormatPattern::MediumGray,
        "dark_gray" => FormatPattern::DarkGray,
        "light_gray" => FormatPattern::LightGray,
        "dark_horizontal" => FormatPattern::DarkHorizontal,
        "dark_vertical" => FormatPattern::DarkVertical,
        "dark_down" => FormatPattern::DarkDown,
        "dark_up" => FormatPattern::DarkUp,
        "dark_grid" => FormatPattern::DarkGrid,
        "dark_trellis" => FormatPattern::DarkTrellis,
        "light_horizontal" => FormatPattern::LightHorizontal,
        "light_vertical" => FormatPattern::LightVertical,
        "light_down" => FormatPattern::LightDown,
        "light_up" => FormatPattern::LightUp,
        "light_grid" => FormatPattern::LightGrid,
        "light_trellis" => FormatPattern::LightTrellis,
        "gray125" => FormatPattern::Gray125,
        "gray0625" => FormatPattern::Gray0625,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "invalid pattern '{other}' (valid: none, solid, medium_gray, dark_gray, \
                 light_gray, dark_horizontal, dark_vertical, dark_down, dark_up, dark_grid, \
                 dark_trellis, light_horizontal, light_vertical, light_down, light_up, \
                 light_grid, light_trellis, gray125, gray0625)"
            )))
        }
    })
}

fn parse_underline(s: &str) -> PyResult<FormatUnderline> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "none" => FormatUnderline::None,
        "single" => FormatUnderline::Single,
        "double" => FormatUnderline::Double,
        "single_accounting" => FormatUnderline::SingleAccounting,
        "double_accounting" => FormatUnderline::DoubleAccounting,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "invalid underline '{other}' (valid: none, single, double, \
                 single_accounting, double_accounting)"
            )))
        }
    })
}

fn parse_script(s: &str) -> PyResult<FormatScript> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "none" => FormatScript::None,
        "super" | "superscript" => FormatScript::Superscript,
        "sub" | "subscript" => FormatScript::Subscript,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "invalid script '{other}' (valid: none, super, superscript, sub, subscript)"
            )))
        }
    })
}

fn parse_diagonal_type(s: &str) -> PyResult<FormatDiagonalBorder> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "none" => FormatDiagonalBorder::None,
        "border_up" => FormatDiagonalBorder::BorderUp,
        "border_down" => FormatDiagonalBorder::BorderDown,
        "border_up_down" => FormatDiagonalBorder::BorderUpDown,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
            "invalid diagonal_type '{other}' (valid: none, border_up, border_down, border_up_down)"
        )))
        }
    })
}

fn parse_font_scheme(s: &str) -> PyResult<FontScheme> {
    Ok(match s.to_ascii_lowercase().as_str() {
        "none" => FontScheme::None,
        "body" => FontScheme::Body,
        "headings" | "heading" => FontScheme::Headings,
        other => {
            return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                "invalid font_scheme '{other}' (valid: none, body, headings)"
            )))
        }
    })
}

// Not a `///` doc comment: pyo3 turns those into `__doc__`, which then
// shadows the richer stub entry in `rustpy_xlsxwriter.pyi` — the one
// mypy, IDEs and the docs site all read. Keep the prose in one place.
// Python-facing cell format. Chainable; each setter returns `self`.
#[pyclass(from_py_object)]
#[derive(Clone)]
pub struct Format {
    pub inner: XlsxFormat,
}

/// A number argument that refuses a bool, which Python counts as an int.
struct Num<T>(T);

impl<'a, 'py, T> FromPyObject<'a, 'py> for Num<T>
where
    T: FromPyObject<'a, 'py>,
    T::Error: Into<PyErr>,
{
    type Error = PyErr;

    fn extract(ob: pyo3::Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        if crate::options::is_bool(&ob) {
            return Err(pyo3::exceptions::PyTypeError::new_err(
                "expected a number, not bool",
            ));
        }
        T::extract(ob).map(Num).map_err(Into::into)
    }
}

/// Generate the chainable `#[pymethods]` for [`Format`]. Every setter has one
/// of four identical shapes, so they are produced from compact lists instead of
/// ~40 hand-written near-duplicate methods. (The whole `#[pymethods] impl` is
/// emitted by this macro because the pyo3 attribute macro must see literal
/// method items — it cannot see through an inner declarative macro.)
///
/// - `flags`: no-arg toggles → `self.inner.set_x()`
/// - `values`: one primitive arg passed straight through
/// - `strs`: one `&str` arg passed straight through
/// - `parsed`: one `&str` arg validated through a `parse_*` fn first
macro_rules! format_methods {
    (
        flags: [$($flag:ident),* $(,)?],
        values: [$(($vname:ident, $vty:ty)),* $(,)?],
        strs: [$($sname:ident),* $(,)?],
        parsed: [$(($pname:ident, $pparse:ident)),* $(,)?],
    ) => {
        #[pymethods]
        impl Format {
            #[new]
            fn new() -> Self {
                Format { inner: XlsxFormat::new() }
            }

            $(
                fn $flag(mut slf: PyRefMut<'_, Self>) -> PyRefMut<'_, Self> {
                    slf.inner = std::mem::take(&mut slf.inner).$flag();
                    slf
                }
            )*

            $(
                fn $vname(mut slf: PyRefMut<'_, Self>, value: Num<$vty>) -> PyRefMut<'_, Self> {
                    slf.inner = std::mem::take(&mut slf.inner).$vname(value.0);
                    slf
                }
            )*

            $(
                fn $sname<'p>(mut slf: PyRefMut<'p, Self>, value: &str) -> PyRefMut<'p, Self> {
                    slf.inner = std::mem::take(&mut slf.inner).$sname(value);
                    slf
                }
            )*

            $(
                fn $pname<'p>(
                    mut slf: PyRefMut<'p, Self>,
                    value: &str,
                ) -> PyResult<PyRefMut<'p, Self>> {
                    let parsed = $pparse(value)?;
                    slf.inner = std::mem::take(&mut slf.inner).$pname(parsed);
                    Ok(slf)
                }
            )*

            // Only setter with a defaulted argument, kept explicit.
            #[pyo3(signature = (style = "single"))]
            fn set_underline<'p>(
                mut slf: PyRefMut<'p, Self>,
                style: &str,
            ) -> PyResult<PyRefMut<'p, Self>> {
                let u = parse_underline(style)?;
                slf.inner = std::mem::take(&mut slf.inner).set_underline(u);
                Ok(slf)
            }

            // The crate ignores any other angle with only a line on stderr.
            #[pyo3(signature = (degrees, /))]
            fn set_rotation<'p>(
                mut slf: PyRefMut<'p, Self>,
                degrees: Num<i16>,
            ) -> PyResult<PyRefMut<'p, Self>> {
                let degrees = degrees.0;
                if !(-90..=90).contains(&degrees) && degrees != 270 {
                    return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                        "rotation must be -90 to 90 degrees, or 270 for stacked text, not {degrees}"
                    )));
                }
                slf.inner = std::mem::take(&mut slf.inner).set_rotation(degrees);
                Ok(slf)
            }

            // The crate writes NaN or any size into styles.xml as given.
            fn set_font_size<'p>(
                mut slf: PyRefMut<'p, Self>,
                value: Num<f64>,
            ) -> PyResult<PyRefMut<'p, Self>> {
                let value = value.0;
                if !(1.0..=409.0).contains(&value) {
                    return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                        "font size must be 1 to 409 points, not {value}"
                    )));
                }
                slf.inner = std::mem::take(&mut slf.inner).set_font_size(value);
                Ok(slf)
            }

            // The crate ignores any other value with only a line on stderr.
            fn set_reading_direction<'p>(
                mut slf: PyRefMut<'p, Self>,
                value: Num<u8>,
            ) -> PyResult<PyRefMut<'p, Self>> {
                let value = value.0;
                if value > 2 {
                    return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(format!(
                        "reading direction must be 0 (context), 1 (left to right) or 2 \
                         (right to left), not {value}"
                    )));
                }
                slf.inner = std::mem::take(&mut slf.inner).set_reading_direction(value);
                Ok(slf)
            }
        }
    };
}

format_methods! {
    flags: [
        set_bold,
        set_italic,
        set_text_wrap,
        set_shrink,
        set_font_strikethrough,
        set_locked,
        set_unlocked,
        set_hidden,
        set_quote_prefix,
        set_checkbox,
        set_hyperlink,
    ],
    values: [
        (set_font_family, u8),
        (set_font_charset, u8),
        (set_indent, u8),
        (set_num_format_index, u8),
    ],
    strs: [
        set_num_format,
        set_font_name,
    ],
    parsed: [
        (set_font_color, parse_color),
        (set_background_color, parse_color),
        (set_foreground_color, parse_color),
        (set_border_color, parse_color),
        (set_border_top_color, parse_color),
        (set_border_bottom_color, parse_color),
        (set_border_left_color, parse_color),
        (set_border_right_color, parse_color),
        (set_border_diagonal_color, parse_color),
        (set_align, parse_align),
        (set_border, parse_border),
        (set_border_top, parse_border),
        (set_border_bottom, parse_border),
        (set_border_left, parse_border),
        (set_border_right, parse_border),
        (set_border_diagonal, parse_border),
        (set_pattern, parse_pattern),
        (set_font_scheme, parse_font_scheme),
        (set_font_script, parse_script),
        (set_border_diagonal_type, parse_diagonal_type),
    ],
}

/// Every format a data row can need, pre-resolved. Two of these are built per
/// sheet — plain and banded — and picked by row parity.
///
/// Banding deliberately does *not* go through `Worksheet::set_row_format`: a
/// cell written with its own format ignores the row's, so a column carrying a
/// number format comes out unshaded and the banding looks broken. Every cell on
/// a band row instead gets an explicit format that already carries the fill.
pub struct RowPalette {
    /// For strings, bools and blanks — cells that otherwise carry no format.
    pub text: Option<XlsxFormat>,
    pub float: Option<XlsxFormat>,
    pub datetime: XlsxFormat,
    /// For times of day. A time is a fraction of a day, so the datetime format
    /// would show it as a date in January 1900.
    pub time: XlsxFormat,
    /// For a number in a column whose cells inherit a datetime column
    /// format: General as a format of its own, since the default format is
    /// the one a cell leaves unset.
    pub general: XlsxFormat,
    pub cols: Vec<Option<Format>>,
    /// The `index_columns` mask and this palette with bold merged into every
    /// format, for those columns; see [`RowPalette::for_col`].
    pub index: Option<(Vec<bool>, Box<RowPalette>)>,
}

/// Number format for time-of-day cells. `column_formats` overrides it, for
/// example with `hh:mm:ss.000` to show milliseconds.
pub const TIME_FORMAT: &str = "hh:mm:ss";

impl RowPalette {
    /// Borrow the column override for `idx`, mirroring [`col_override`].
    pub fn col(&self, idx: usize) -> Option<&XlsxFormat> {
        col_override(&self.cols, idx)
    }

    /// The palette for column `idx`: the bold one for an `index_columns`
    /// column, whose cells would otherwise lose the column's bold to their
    /// own formats.
    pub fn for_col(&self, idx: usize) -> &RowPalette {
        match &self.index {
            Some((mask, bold)) if mask.get(idx).copied().unwrap_or(false) => bold,
            _ => self,
        }
    }

    /// This palette with `bold` merged into every format, the cell's own
    /// properties winning. Cells that would carry no format get `bold`.
    fn with_bold(&self, bold: &XlsxFormat) -> RowPalette {
        let merged = |f: &Option<XlsxFormat>| {
            Some(f.as_ref().map_or_else(|| bold.clone(), |f| f.merge(bold)))
        };
        RowPalette {
            text: merged(&self.text),
            float: merged(&self.float),
            datetime: self.datetime.merge(bold),
            time: self.time.merge(bold),
            general: self.general.merge(bold),
            cols: self
                .cols
                .iter()
                .map(|c| {
                    c.as_ref().map(|f| Format {
                        inner: f.inner.merge(bold),
                    })
                })
                .collect(),
            index: None,
        }
    }

    /// Formats for the `count` formula columns after the `first` data
    /// columns: each column's own, or the row's band and row format.
    pub fn formula_fmts(&self, first: usize, count: usize) -> Vec<Option<&XlsxFormat>> {
        (first..first + count)
            .map(|c| {
                let p = self.for_col(c);
                p.col(c).or(p.text.as_ref())
            })
            .collect()
    }

    /// This palette for a row with a `row_formats` entry. A cell written
    /// with its own format ignores the row's, so the row's is merged into
    /// each format here; the cell's own properties win. Built per such row,
    /// which are few.
    pub fn with_row_format(&self, row: &XlsxFormat) -> RowPalette {
        RowPalette {
            text: self.text.as_ref().map(|f| f.merge(row)),
            float: self.float.as_ref().map(|f| f.merge(row)),
            datetime: self.datetime.merge(row),
            time: self.time.merge(row),
            // General only stops a datetime column format being inherited,
            // so a number format of the row's wins over it.
            general: row.merge(&self.general),
            cols: self
                .cols
                .iter()
                .map(|c| {
                    c.as_ref().map(|f| Format {
                        inner: f.inner.merge(row),
                    })
                })
                .collect(),
            index: self
                .index
                .as_ref()
                .map(|(mask, bold)| (mask.clone(), Box::new(bold.with_row_format(row)))),
        }
    }
}

/// Build the plain palette and, when `band_color` is set, its shaded twin.
pub fn build_palettes(
    col_formats: &[Option<Format>],
    float_fmt: Option<&XlsxFormat>,
    datetime_fmt: &XlsxFormat,
    band_color: Option<&str>,
    index: Option<(Vec<bool>, &XlsxFormat)>,
) -> PyResult<(RowPalette, Option<RowPalette>)> {
    let general = XlsxFormat::new().set_num_format("General");
    let mut plain = RowPalette {
        text: None,
        float: float_fmt.cloned(),
        datetime: datetime_fmt.clone(),
        time: XlsxFormat::new().set_num_format(TIME_FORMAT),
        general: general.clone(),
        cols: col_formats.to_vec(),
        index: None,
    };

    let mut banded = match band_color {
        None => None,
        Some(color) => {
            let fill = parse_color(color)?;
            Some(RowPalette {
                text: Some(XlsxFormat::new().set_background_color(fill)),
                // A sheet with no float format still needs a shaded twin for
                // its numeric cells, hence `unwrap_or_default` rather than `map`.
                float: Some(
                    float_fmt
                        .cloned()
                        .unwrap_or_default()
                        .set_background_color(fill),
                ),
                datetime: datetime_fmt.clone().set_background_color(fill),
                time: XlsxFormat::new()
                    .set_num_format(TIME_FORMAT)
                    .set_background_color(fill),
                general: general.set_background_color(fill),
                cols: col_formats
                    .iter()
                    .map(|c| {
                        c.as_ref().map(|f| Format {
                            inner: f.inner.clone().set_background_color(fill),
                        })
                    })
                    .collect(),
                index: None,
            })
        }
    };
    if let Some((mask, bold)) = index.filter(|(mask, _)| mask.contains(&true)) {
        plain.index = Some((mask.clone(), Box::new(plain.with_bold(bold))));
        if let Some(b) = banded.as_mut() {
            b.index = Some((mask, Box::new(b.with_bold(bold))));
        }
    }
    Ok((plain, banded))
}

/// Borrow the inner `rust_xlsxwriter::Format` for column `idx`, if one was
/// resolved. Used per-cell to let an explicit column format win over the
/// sheet-wide float/datetime format.
pub fn col_override(col_formats: &[Option<Format>], idx: usize) -> Option<&XlsxFormat> {
    col_formats
        .get(idx)
        .and_then(|o| o.as_ref())
        .map(|f| &f.inner)
}

/// Apply resolved per-column formats to the worksheet via `set_column_format`.
/// Must be called BEFORE data rows are written (constant-memory mode).
/// Taken from the plain palette, so an `index_columns` column's format has
/// bold merged in.
pub fn apply_column_formats(
    worksheet: &mut rust_xlsxwriter::Worksheet,
    plain: &RowPalette,
) -> PyResult<()> {
    for col in 0..plain.cols.len() {
        if let Some(f) = plain.for_col(col).col(col) {
            worksheet
                .set_column_format(col as u16, f)
                .map_err(crate::errors::xlsx_err)?;
        }
    }
    Ok(())
}

/// Resolve `column_formats` (dict by header name or positional list of Format)
/// into a per-column `Vec<Option<Format>>` aligned to `headers`. Unknown dict
/// names warn and are skipped. A non-Format value raises `TypeError`.
pub fn resolve_column_formats(
    spec: Option<&Bound<'_, PyAny>>,
    headers: &[String],
    sheet: &str,
    py: Python,
) -> PyResult<Vec<Option<Format>>> {
    let mut out: Vec<Option<Format>> = vec![None; headers.len()];
    let Some(spec) = spec else { return Ok(out) };

    if let Ok(dict) = spec.cast::<PyDict>() {
        for (key, val) in dict.iter() {
            let name = crate::options::key_str(&key, "column_formats")?;
            let fmt: Format = val.extract().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "column_formats values must be Format objects",
                )
            })?;
            match headers.iter().position(|h| h == &name) {
                Some(idx) => out[idx] = Some(fmt),
                None => warn_py(
                    py,
                    &format!("column_formats on sheet '{sheet}': unknown column '{name}', skipped"),
                )?,
            }
        }
    } else if spec.cast::<PyList>().is_ok() || spec.cast::<PyTuple>().is_ok() {
        for (idx, item) in spec.try_iter()?.enumerate() {
            let item = item?;
            if idx >= out.len() {
                warn_py(
                    py,
                    &format!(
                        "column_formats on sheet '{sheet}': index {idx} out of range ({} \
                         columns), skipped",
                        out.len()
                    ),
                )?;
                continue;
            }
            if item.is_none() {
                continue;
            }
            let fmt: Format = item.extract().map_err(|_| {
                PyErr::new::<pyo3::exceptions::PyTypeError, _>(
                    "column_formats values must be Format objects or None",
                )
            })?;
            out[idx] = Some(fmt);
        }
    } else {
        return Err(PyErr::new::<pyo3::exceptions::PyValueError, _>(
            "column_formats must be a dict (by column name) or a list or tuple (positional)",
        ));
    }
    Ok(out)
}
