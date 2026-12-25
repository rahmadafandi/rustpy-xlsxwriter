//! Images anchored to cells, parsed from an `images` list.
//!
//! Unlike everything else in a sheet here, an image is not tied to a column of
//! data — it floats above the grid — so it is placed by row and column index
//! rather than by header name, and given as a list rather than a mapping.
//!
//! The source is either a `path` or raw `data`, the second being what a web
//! handler has: a logo already in memory with no file to point at.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict, PyList, PyTuple};
use rust_xlsxwriter::{Image, Worksheet};

use crate::errors::{xlsx_err, LAST_COL, LAST_ROW};
use crate::options::{extract_as, opt_at, reject_unknown_keys, value_err};

const KEYS: [&str; 11] = [
    "path",
    "data",
    "row",
    "col",
    "scale",
    "scale_x",
    "scale_y",
    "fit_to_cell",
    "keep_aspect_ratio",
    "alt_text",
    "url",
];

/// One placed image: where it goes, and how.
pub struct Placed {
    row: u32,
    col: u16,
    image: Image,
    fit_to_cell: bool,
    keep_aspect_ratio: bool,
}

#[derive(Default)]
pub struct Images(Vec<Placed>);

fn build(map: &Bound<'_, PyDict>, index: usize) -> PyResult<Placed> {
    let at = format!("images[{index}]");
    reject_unknown_keys(map, &at, &KEYS)?;

    let mut source = "its data".to_string();
    let mut image = match (map.get_item("path")?, map.get_item("data")?) {
        (Some(_), Some(_)) => {
            return Err(value_err(format!(
                "images[{index}]: give 'path' or 'data', not both"
            )))
        }
        (Some(path), None) => {
            let path = path.extract::<std::path::PathBuf>().map_err(|_| {
                value_err(format!(
                    "{at}: 'path' must be a str or os.PathLike, not {}",
                    path.get_type()
                        .name()
                        .map_or_else(|_| "?".into(), |n| n.to_string())
                ))
            })?;
            source = format!("'{}'", path.display());
            Image::new(path)
        }
        (None, Some(data)) => Image::new_from_buffer(&extract_as::<Vec<u8>>(&data, "data", &at)?),
        (None, None) => {
            return Err(value_err(format!(
                "images[{index}]: needs 'path' or 'data'"
            )))
        }
    }
    // Which image, and from where: the crate's message names neither.
    .map_err(|e| match e {
        rust_xlsxwriter::XlsxError::IoError(io) => {
            crate::atomic_file::os_err(&io, format!("{at}: cannot read {source}: {io}"))
        }
        rust_xlsxwriter::XlsxError::UnknownImageType
        | rust_xlsxwriter::XlsxError::ImageDimensionError => {
            value_err(format!("{at}: cannot use {source}: {e}"))
        }
        e => xlsx_err(e),
    })?;

    // `scale` is the shorthand for the common case of resizing both axes
    // together; the per-axis keys win where they are given. The crate drops a
    // scale of 0 or less, writes NaN into the drawing, and loops for as long
    // as it takes to count the rows a vast one covers.
    let scale = |key: &str| -> PyResult<Option<f64>> {
        let s = crate::options::opt_num_at::<f64>(map, key, &at)?;
        match s {
            Some(v) if !(v.is_finite() && v > 0.0) => Err(value_err(format!(
                "{at}: '{key}' must be a finite number above 0, not {v}"
            ))),
            _ => Ok(s),
        }
    };
    let both = scale("scale")?;
    let scale_x = scale("scale_x")?.or(both);
    let scale_y = scale("scale_y")?.or(both);
    if let Some(s) = scale_x {
        image = image.set_scale_width(s);
    }
    if let Some(s) = scale_y {
        image = image.set_scale_height(s);
    }
    if let Some(v) = opt_at::<String>(map, "alt_text", &at)? {
        image = image.set_alt_text(v);
    }
    if let Some(v) = opt_at::<String>(map, "url", &at)? {
        image = image
            .set_url(rust_xlsxwriter::Url::new(v))
            .map_err(|e| value_err(format!("{at}: {e}")))?;
    }

    let fit_to_cell = opt_at(map, "fit_to_cell", &at)?.unwrap_or(false);
    let keep_aspect_ratio = opt_at(map, "keep_aspect_ratio", &at)?.unwrap_or(true);
    if !fit_to_cell && map.get_item("keep_aspect_ratio")?.is_some() {
        return Err(value_err(format!(
            "images[{index}]: 'keep_aspect_ratio' only applies with 'fit_to_cell'"
        )));
    }
    if fit_to_cell {
        // The crate sizes a fitted image from its cell and drops any scale.
        for key in ["scale", "scale_x", "scale_y"] {
            if map.contains(key)? {
                return Err(value_err(format!(
                    "images[{index}]: '{key}' does nothing with 'fit_to_cell', which sizes \
                     the image to its cell"
                )));
            }
        }
    }

    let at = format!("images[{index}]");
    let row = crate::options::opt_num_at(map, "row", &at)?.unwrap_or(0);
    let col = crate::options::opt_num_at(map, "col", &at)?.unwrap_or(0);
    // A fitted image is checked against its cell in `apply`, once the cell's
    // size is final.
    let size = |px: f64, dpi: f64, s: Option<f64>| px * s.unwrap_or(1.0) * 96.0 / dpi;
    let (width, height) = if fit_to_cell {
        (0.0, 0.0)
    } else {
        (
            size(image.width(), image.width_dpi(), scale_x),
            size(image.height(), image.height_dpi(), scale_y),
        )
    };
    // The key that set the size on this axis, for the error.
    let key = |axis: &'static str| -> PyResult<&'static str> {
        Ok(if map.contains(axis)? {
            axis
        } else if map.contains("scale")? {
            "scale"
        } else {
            "the image's own size"
        })
    };
    crate::charts::check_extent(
        &at,
        row,
        col,
        (key("scale_x")?, width),
        (key("scale_y")?, height),
    )?;

    Ok(Placed {
        row,
        col,
        image,
        fit_to_cell,
        keep_aspect_ratio,
    })
}

impl Images {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Images(out));
        };
        crate::options::refuse_dict(spec, "images")?;
        for (index, item) in spec
            .try_iter()
            .map_err(|_| value_err("images must be a list of dicts".to_string()))?
            .enumerate()
        {
            let item = item?;
            let map = item
                .cast::<PyDict>()
                .map_err(|_| value_err(format!("images[{index}]: each image must be a dict")))?;
            out.push(build(map, index)?);
        }
        // The crate keys images by anchor cell, so a second one there would
        // silently replace the first.
        let mut seen = std::collections::HashMap::new();
        for (index, p) in out.iter().enumerate() {
            if let Some(first) = seen.insert((p.row, p.col), index) {
                return Err(crate::charts::same_cell(
                    "images", first, index, p.row, p.col,
                ));
            }
        }
        Ok(Images(out))
    }

    /// Applied after the data and the column widths, autofit included, so a
    /// `fit_to_cell` image takes its cell's final size.
    ///
    /// An image is a drawing anchored to a cell rather than a cell write, so
    /// constant-memory mode has nothing to revisit and the sheet keeps it.
    pub fn apply(
        &self,
        worksheet: &mut Worksheet,
        layout: &crate::layout::SheetLayout,
        headers: &[String],
        autofit: bool,
        column_width: Option<f64>,
        column_widths: Option<&Bound<'_, PyAny>>,
    ) -> PyResult<()> {
        let cell = Cell {
            layout,
            headers,
            autofit,
            column_width,
            column_widths,
        };
        for (index, placed) in self.0.iter().enumerate() {
            if placed.fit_to_cell {
                check_fit(
                    index,
                    placed,
                    cell.width(placed.col)?,
                    cell.height(placed.row),
                )?;
                worksheet.insert_image_fit_to_cell(
                    placed.row,
                    placed.col,
                    &placed.image,
                    placed.keep_aspect_ratio,
                )
            } else {
                worksheet.insert_image(placed.row, placed.col, &placed.image)
            }
            .map_err(xlsx_err)?;
        }
        Ok(())
    }
}

/// A cell's size in pixels as the crate will have it, worked out from the
/// options that set it: the crate keeps its own sizes private.
struct Cell<'a, 'py> {
    layout: &'a crate::layout::SheetLayout,
    headers: &'a [String],
    autofit: bool,
    column_width: Option<f64>,
    column_widths: Option<&'a Bound<'py, PyAny>>,
}

impl Cell<'_, '_> {
    /// `None` where autofit chose the width, which only the crate knows.
    fn width(&self, col: u16) -> PyResult<Option<u32>> {
        let i = usize::from(col);
        if self.layout.outline.hides_column(i, self.headers) {
            return Ok(Some(0));
        }
        let Some(name) = self.headers.get(i) else {
            return Ok(Some(64));
        };
        // As `apply_column_widths` reads them: a per-column width over the
        // uniform one, and an invalid width skipped.
        let valid = |w: &f64| w.is_finite() && *w >= 0.0;
        // `apply_column_widths` has run already and refused a bad type.
        let given = match self.column_widths {
            Some(spec) if spec.cast::<PyDict>().is_ok() => spec.get_item(name).ok(),
            Some(spec) if spec.cast::<PyList>().is_ok() || spec.cast::<PyTuple>().is_ok() => {
                spec.get_item(i).ok()
            }
            _ => None,
        };
        let given = given
            .filter(|w| !w.is_none())
            .map(|w| w.extract::<f64>())
            .transpose()?
            .filter(valid);
        let given = given.or(self.column_width.filter(valid));
        Ok(
            match given.map(|w| w.min(crate::column_widths::MAX_COLUMN_WIDTH)) {
                // The crate's character-width-to-pixel conversion for its
                // default font, capped at Excel's 255 characters.
                Some(w) if w < 1.0 => Some((w * 12.0).round() as u32),
                Some(w) => Some(((w * 7.0).round() as u32 + 5).min(1790)),
                None if self.autofit => None,
                None => Some(64),
            },
        )
    }

    fn height(&self, row: u32) -> u32 {
        if self.layout.outline.hides_row(row) {
            return 0;
        }
        self.layout
            .row_heights
            .iter()
            .rev()
            .find(|(r, _)| *r == row)
            .map_or(20, |(_, h)| (h * 4.0 / 3.0).round() as u32)
    }
}

/// Refuse a fitted image the crate would write wrong: on a 0-sized or hidden
/// cell it keeps the image's own size, and one that fills its cell ends at
/// offset 0 of the next, which past Excel's last row or column is not there.
fn check_fit(index: usize, placed: &Placed, width: Option<u32>, height: u32) -> PyResult<()> {
    let (row, col) = (placed.row, placed.col);
    let at = format!("images[{index}] at row {row}, col {col}");
    if width == Some(0) || height == 0 {
        let (what, size) = if height == 0 {
            ("row", "high")
        } else {
            ("column", "wide")
        };
        return Err(value_err(format!(
            "{at}: 'fit_to_cell' has no cell to fit to, its {what} is hidden or 0 {size}"
        )));
    }
    let fills = match width {
        // The crate's own scaling, step for step, so the comparison with the
        // cell comes out as it does there.
        Some(width) => {
            let image = &placed.image;
            let (w, h) = (f64::from(width), f64::from(height));
            let mut scale_x = (w / image.width()) * (image.width_dpi() / 96.0);
            let mut scale_y = (h / image.height()) * (image.height_dpi() / 96.0);
            if placed.keep_aspect_ratio {
                let s = scale_x.min(scale_y);
                (scale_x, scale_y) = (s, s);
            }
            (
                image.width() * scale_x * 96.0 / image.width_dpi() >= w,
                image.height() * scale_y * 96.0 / image.height_dpi() >= h,
            )
        }
        // ponytail: autofit's width is the crate's alone, so assume the image
        // fills both ways; only matters on Excel's last row or column.
        None => (true, true),
    };
    let past = |size: &str, what: &str| {
        Err(value_err(format!(
            "{at}: 'fit_to_cell' fills its cell's {size}, which reaches past Excel's last {what}"
        )))
    };
    if fills.0 && col as usize == LAST_COL {
        return past("width", "column");
    }
    if fills.1 && row == LAST_ROW {
        return past("height", "row");
    }
    Ok(())
}
