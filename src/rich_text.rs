//! Text with more than one style in a cell, such as one bold word.
//!
//! A `RichText` is a value like any other in the data, so it rides through
//! records and object columns without an option of its own. CSV has no
//! styles and writes its plain text.

use pyo3::prelude::*;
use pyo3::types::{PyString, PyTuple};
use rust_xlsxwriter::{Format as XlsxFormat, Worksheet};

use crate::options::value_err;
use crate::worksheet::xlsx_err;

// Not a `///` doc comment: pyo3 would turn it into `__doc__` and shadow the
// stub entry in `rustpy_xlsxwriter.pyi`.
// Segments of text, each plain or with its own Format.
#[pyclass(frozen)]
pub struct RichText {
    segments: Vec<(XlsxFormat, String)>,
}

#[pymethods]
impl RichText {
    #[new]
    #[pyo3(signature = (*segments))]
    fn new(segments: &Bound<'_, PyTuple>) -> PyResult<Self> {
        let mut out = Vec::with_capacity(segments.len());
        for item in segments.iter() {
            let (text, format) = if let Ok(s) = item.cast::<PyString>() {
                (s.to_str()?.to_owned(), XlsxFormat::default())
            } else if let Ok((text, format)) = item.extract::<(String, crate::format::Format)>() {
                (text, format.inner)
            } else {
                return Err(value_err(
                    "RichText segments are text, or (text, Format) pairs".into(),
                ));
            };
            if text.is_empty() {
                return Err(value_err("RichText segments cannot be empty".into()));
            }
            out.push((format, text));
        }
        if out.is_empty() {
            return Err(value_err("RichText needs at least one segment".into()));
        }
        Ok(RichText { segments: out })
    }

    fn __str__(&self) -> String {
        self.plain()
    }

    fn __repr__(&self) -> String {
        format!("RichText({:?})", self.plain())
    }
}

impl RichText {
    pub fn plain(&self) -> String {
        self.segments.iter().map(|(_, t)| t.as_str()).collect()
    }

    pub fn write(
        &self,
        worksheet: &mut Worksheet,
        row: u32,
        col: u16,
        cell_format: Option<&XlsxFormat>,
    ) -> PyResult<()> {
        let parts: Vec<(&XlsxFormat, &str)> =
            self.segments.iter().map(|(f, t)| (f, t.as_str())).collect();
        match cell_format {
            Some(f) => worksheet.write_rich_string_with_format(row, col, &parts, f),
            None => worksheet.write_rich_string(row, col, &parts),
        }
        .map_err(xlsx_err)?;
        Ok(())
    }
}
