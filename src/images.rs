//! Images anchored to cells, parsed from an `images` list.
//!
//! Unlike everything else in a sheet here, an image is not tied to a column of
//! data — it floats above the grid — so it is placed by row and column index
//! rather than by header name, and given as a list rather than a mapping.
//!
//! The source is either a `path` or raw `data`, the second being what a web
//! handler has: a logo already in memory with no file to point at.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{Image, Worksheet};

use crate::options::{opt, reject_unknown_keys, value_err};
use crate::worksheet::xlsx_err;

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
    reject_unknown_keys(map, &format!("images[{index}]"), &KEYS)?;

    let mut image = match (map.get_item("path")?, map.get_item("data")?) {
        (Some(_), Some(_)) => {
            return Err(value_err(format!(
                "images[{index}]: give 'path' or 'data', not both"
            )))
        }
        (Some(path), None) => Image::new(path.extract::<std::path::PathBuf>()?),
        (None, Some(data)) => Image::new_from_buffer(&data.extract::<Vec<u8>>()?),
        (None, None) => {
            return Err(value_err(format!(
                "images[{index}]: needs 'path' or 'data'"
            )))
        }
    }
    .map_err(xlsx_err)?;

    // `scale` is the shorthand for the common case of resizing both axes
    // together; the per-axis keys win where they are given. The crate drops a
    // scale of 0 or less, writes NaN into the drawing, and loops for as long
    // as it takes to count the rows a vast one covers.
    let at = format!("images[{index}]");
    let scale = |key: &str| -> PyResult<Option<f64>> {
        let s = opt::<f64>(map, key)?;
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
    if let Some(v) = map.get_item("alt_text")? {
        image = image.set_alt_text(v.extract::<String>()?);
    }
    if let Some(v) = map.get_item("url")? {
        image = image
            .set_url(rust_xlsxwriter::Url::new(v.extract::<String>()?))
            .map_err(xlsx_err)?;
    }

    let fit_to_cell = match map.get_item("fit_to_cell")? {
        Some(v) => v.extract()?,
        None => false,
    };
    let keep_aspect_ratio = match map.get_item("keep_aspect_ratio")? {
        Some(v) => v.extract()?,
        None => true,
    };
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

    let row = opt(map, "row")?.unwrap_or(0);
    let col = opt(map, "col")?.unwrap_or(0);
    // Fitted to its cell, the image cannot reach past it.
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
    pub fn apply(&self, worksheet: &mut Worksheet) -> PyResult<()> {
        for placed in &self.0 {
            if placed.fit_to_cell {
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
