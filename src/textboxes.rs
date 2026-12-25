//! Textboxes floating above the grid, from a `textboxes` list: a caption, a
//! disclaimer or a callout beside the data. Placed by row and column index,
//! like images, since they belong to no column.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict, PyString};
use rust_xlsxwriter::{
    Shape, ShapeFont, ShapeFormat, ShapeLine, ShapeSolidFill, ShapeText,
    ShapeTextHorizontalAlignment, ShapeTextVerticalAlignment, Worksheet,
};

use crate::errors::xlsx_err;
use crate::options::{color_at, extract_as, opt_at, reject_unknown_keys, value_err};

const KEYS: [&str; 15] = [
    "text",
    "row",
    "col",
    "width",
    "height",
    "fill",
    "border",
    "font_color",
    "font_size",
    "bold",
    "italic",
    "align",
    "valign",
    "url",
    "alt_text",
];

#[derive(Default)]
pub struct Textboxes(Vec<(u32, u16, Shape)>);

fn build(map: &Bound<'_, PyDict>, index: usize) -> PyResult<(u32, u16, Shape)> {
    let at = format!("textboxes[{index}]");
    reject_unknown_keys(map, &at, &KEYS)?;
    let text: String = map
        .get_item("text")?
        .ok_or_else(|| value_err(format!("{at}: needs 'text'")))
        .and_then(|v| extract_as(&v, "text", &at))?;
    let color = |key: &str| -> PyResult<Option<rust_xlsxwriter::Color>> {
        opt_at::<String>(map, key, &at)?
            .map(|c| color_at(&c, &at))
            .transpose()
    };

    let mut shape = Shape::textbox().set_text(text);
    let width = crate::charts::size_opt(map, &at, "width", 5)?;
    let height = crate::charts::size_opt(map, &at, "height", 5)?;
    if let Some(w) = width {
        shape = shape.set_width(w);
    }
    if let Some(h) = height {
        shape = shape.set_height(h);
    }

    let mut format = ShapeFormat::new();
    if let Some(c) = color("fill")? {
        format = format.set_solid_fill(&ShapeSolidFill::new().set_color(c));
    }
    match map.get_item("border")? {
        // numpy's bool too, which is no PyBool.
        Some(v) if !v.is_instance_of::<PyString>() && v.extract::<bool>().is_ok() => {
            if !v.extract::<bool>()? {
                format = format.set_no_line();
            }
        }
        Some(v) => {
            let c = color_at(
                &v.extract::<String>().map_err(|_| {
                    value_err(format!("{at}: 'border' is a colour, or False for none"))
                })?,
                &at,
            )?;
            format = format.set_line(&ShapeLine::new().set_color(c));
        }
        None => {}
    }
    shape = shape.set_format(&format);

    let mut font = ShapeFont::new();
    if let Some(c) = color("font_color")? {
        font = font.set_color(c);
    }
    if let Some(size) = crate::options::opt_num_at::<f64>(map, "font_size", &at)? {
        // Excel's range. The crate writes any other size, and the file opens
        // as damaged.
        if !(1.0..=4000.0).contains(&size) {
            return Err(value_err(format!(
                "{at}: 'font_size' must be 1 to 4000 points, not {size}"
            )));
        }
        font = font.set_size(size);
    }
    if opt_at(map, "bold", &at)?.unwrap_or(false) {
        font = font.set_bold();
    }
    if opt_at(map, "italic", &at)?.unwrap_or(false) {
        font = font.set_italic();
    }
    shape = shape.set_font(&font);

    let mut options = ShapeText::new();
    if let Some(a) = opt_at::<String>(map, "align", &at)? {
        options = options.set_horizontal_alignment(match a.as_str() {
            "left" => ShapeTextHorizontalAlignment::Left,
            "center" => ShapeTextHorizontalAlignment::Center,
            "right" => ShapeTextHorizontalAlignment::Right,
            other => {
                return Err(value_err(format!(
                    "{at}: unknown align '{other}' (expected left, center or right)"
                )))
            }
        });
    }
    if let Some(a) = opt_at::<String>(map, "valign", &at)? {
        options = options.set_vertical_alignment(match a.as_str() {
            "top" => ShapeTextVerticalAlignment::Top,
            "middle" => ShapeTextVerticalAlignment::Middle,
            "bottom" => ShapeTextVerticalAlignment::Bottom,
            other => {
                return Err(value_err(format!(
                    "{at}: unknown valign '{other}' (expected top, middle or bottom)"
                )))
            }
        });
    }
    shape = shape.set_text_options(&options);

    if let Some(url) = opt_at::<String>(map, "url", &at)? {
        shape = shape
            .set_url(url.as_str())
            .map_err(|e| value_err(format!("{at}: {e}")))?;
    }
    if let Some(alt) = opt_at::<String>(map, "alt_text", &at)? {
        shape = shape.set_alt_text(alt);
    }
    let (row, col) = (
        crate::options::opt_num_at(map, "row", &at)?.unwrap_or(0),
        crate::options::opt_num_at(map, "col", &at)?.unwrap_or(0),
    );
    crate::charts::check_extent(
        &at,
        row,
        col,
        crate::charts::sized("width", width, 192),
        crate::charts::sized("height", height, 120),
    )?;
    Ok((row, col, shape))
}

impl Textboxes {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Textboxes(out));
        };
        crate::options::refuse_dict(spec, "textboxes")?;
        for (index, item) in spec
            .try_iter()
            .map_err(|_| value_err("textboxes must be a list of dicts".to_string()))?
            .enumerate()
        {
            let item = item?;
            let map = item.cast::<PyDict>().map_err(|_| {
                value_err(format!("textboxes[{index}]: each textbox must be a dict"))
            })?;
            out.push(build(map, index)?);
        }
        // Keyed by anchor cell in the crate: a second one there replaces the
        // first.
        let mut seen = std::collections::HashMap::new();
        for (index, (row, col, _)) in out.iter().enumerate() {
            if let Some(first) = seen.insert((*row, *col), index) {
                return Err(crate::charts::same_cell(
                    "textboxes",
                    first,
                    index,
                    *row,
                    *col,
                ));
            }
        }
        Ok(Textboxes(out))
    }

    /// Before the data, like images: a drawing, not a cell write, so
    /// constant-memory mode keeps it.
    pub fn apply(&self, worksheet: &mut Worksheet) -> PyResult<()> {
        for (row, col, shape) in &self.0 {
            worksheet
                .insert_shape(*row, *col, shape)
                .map_err(xlsx_err)?;
        }
        Ok(())
    }
}
