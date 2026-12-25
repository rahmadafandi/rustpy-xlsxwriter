mod arrow_ffi;
mod arrow_writer;
mod atomic_file;
mod buttons;
mod cell;
mod cells;
mod charts;
mod conditional_format;
mod csv_writer;
mod data_types;
mod data_validation;
mod dataframe;
mod errors;
mod filter;
mod format;
mod formula;
mod helpers;
mod ignore_errors;
mod images;
mod layout;
mod notes;
mod options;
mod outline;
mod page_setup;
mod rich_text;
mod sheet_view;
mod sparklines;
mod table;
mod textboxes;
mod utils;
mod workbook_extras;
mod worksheet;

use pyo3::prelude::*;

#[pymodule]
fn rustpy_xlsxwriter(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_function(wrap_pyfunction!(worksheet::write_worksheet, m)?)?;
    m.add_function(wrap_pyfunction!(worksheet::write_worksheets, m)?)?;
    m.add_function(wrap_pyfunction!(utils::validate_sheet_name, m)?)?;
    m.add_function(wrap_pyfunction!(csv_writer::write_csv, m)?)?;
    m.add_class::<format::Format>()?;
    m.add_class::<rich_text::RichText>()?;
    Ok(())
}
