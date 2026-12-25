mod arrow_ffi;
mod arrow_writer;
mod atomic_file;
mod buttons;
mod cells;
mod charts;
mod column_widths;
mod columns;
mod conditional_format;
mod csv_text;
mod csv_writer;
mod data_types;
mod data_validation;
mod dataframe;
mod datetime;
mod errors;
mod excel_write;
mod filter;
mod format;
mod formula;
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
mod value_cascade;
mod workbook_extras;
mod workbook_io;
mod worksheet;

use pyo3::prelude::*;

#[pymodule]
fn rustpy_xlsxwriter(m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add_function(wrap_pyfunction!(worksheet::write_worksheet, m)?)?;
    m.add_function(wrap_pyfunction!(worksheet::write_worksheets, m)?)?;
    m.add_function(wrap_pyfunction!(worksheet::validate_sheet_name, m)?)?;
    m.add_function(wrap_pyfunction!(csv_writer::write_csv, m)?)?;
    m.add_class::<format::Format>()?;
    m.add_class::<rich_text::RichText>()?;
    Ok(())
}
