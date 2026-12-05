//! An Excel table over the header row and the data, from the `table` option.
//!
//! `add_table` writes the header cells and the totals row itself, which
//! constant-memory mode cannot do once those rows are flushed: it prints a line
//! for every cell and drops it. A sheet with a table is therefore written
//! buffered, like one with filter criteria.
// ponytail: buffered for every table; a list or DataFrame knows its length up
// front, so add_table could run before the first data row and stay
// constant-memory if a large table export ever needs it.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyBool, PyDict};
use rust_xlsxwriter::{Formula, Table, TableColumn, TableFunction, TableStyle};

use crate::formula::TotalsCell;
use crate::options::{opt_at, reject_unknown_keys, value_err};

const KEYS: [&str; 7] = [
    "name",
    "style",
    "banded_rows",
    "banded_columns",
    "first_column",
    "last_column",
    "autofilter",
];

macro_rules! styles {
    ($($v:ident),* $(,)?) => { [$(TableStyle::$v),*] };
}

const STYLES: [TableStyle; 61] = styles!(
    None, Light1, Light2, Light3, Light4, Light5, Light6, Light7, Light8, Light9, Light10, Light11,
    Light12, Light13, Light14, Light15, Light16, Light17, Light18, Light19, Light20, Light21,
    Medium1, Medium2, Medium3, Medium4, Medium5, Medium6, Medium7, Medium8, Medium9, Medium10,
    Medium11, Medium12, Medium13, Medium14, Medium15, Medium16, Medium17, Medium18, Medium19,
    Medium20, Medium21, Medium22, Medium23, Medium24, Medium25, Medium26, Medium27, Medium28,
    Dark1, Dark2, Dark3, Dark4, Dark5, Dark6, Dark7, Dark8, Dark9, Dark10, Dark11,
);

/// `"medium9"`, `"Medium 9"`, `"Table Style Medium 9"` and `"TableStyleMedium9"`
/// all reduce to `medium9`.
fn style_key(name: &str) -> String {
    let squashed: String = name.chars().filter(|c| !c.is_whitespace()).collect();
    let lower = squashed.to_ascii_lowercase();
    lower
        .strip_prefix("tablestyle")
        .unwrap_or(&lower)
        .to_string()
}

fn parse_style(name: &str) -> PyResult<TableStyle> {
    let wanted = style_key(name);
    STYLES
        .into_iter()
        .find(|s| style_key(&s.to_string()) == wanted)
        .ok_or_else(|| {
            value_err(format!(
                "table: unknown style '{name}' (light1 to light21, medium1 to medium28, \
                 dark1 to dark11, or none)"
            ))
        })
}

type TableFlag = fn(Table, bool) -> Table;

/// Parse `table=True` or `table={...}`. `False` and `None` mean no table.
pub fn parse(value: Option<&Bound<'_, PyAny>>) -> PyResult<Option<Table>> {
    let Some(value) = value else { return Ok(None) };
    if value.is_instance_of::<PyBool>() {
        return Ok(value.extract::<bool>()?.then(Table::new));
    }
    let map = value
        .cast::<PyDict>()
        .map_err(|_| value_err("table must be True or a dict of table options".into()))?;
    reject_unknown_keys(map, "table", &KEYS)?;

    let mut table = Table::new();
    if let Some(name) = opt_at::<String>(map, "name", "table")? {
        // Checked here, as the crate checks it only for a table it writes,
        // and takes an empty name for its own default.
        if name.is_empty() {
            return Err(value_err("table: 'name' is empty".to_string()));
        }
        rust_xlsxwriter::utility::check_name(&name)
            .map_err(|e| value_err(format!("table: 'name' {name:?} is invalid: {e}")))?;
        table = table.set_name(name);
    }
    if let Some(style) = opt_at::<String>(map, "style", "table")? {
        table = table.set_style(parse_style(&style)?);
    }
    let flags: [(&str, TableFlag); 5] = [
        ("banded_rows", Table::set_banded_rows),
        ("banded_columns", Table::set_banded_columns),
        ("first_column", Table::set_first_column),
        ("last_column", Table::set_last_column),
        ("autofilter", Table::set_autofilter),
    ];
    for (key, set) in flags {
        if let Some(on) = opt_at::<bool>(map, key, "table")? {
            table = set(table, on);
        }
    }
    Ok(Some(table))
}

/// The `SUBTOTAL` code Excel's table totals row uses for each aggregate.
/// `SUBTOTAL` skips rows a filter hides, which a plain `SUM` would not.
pub fn subtotal_code(function: &str) -> u8 {
    match function {
        "AVERAGE" => 101,
        "COUNT" => 102,
        "MAX" => 104,
        "MIN" => 105,
        "PRODUCT" => 106,
        "STDEV" => 107,
        _ => 109, // SUM
    }
}

/// A column name as a structured reference, escaped the way the crate does it.
pub fn structured_name(name: &str) -> String {
    name.replace('\'', "''")
        .replace('#', "'#")
        .replace(']', "']")
        .replace('[', "'[")
}

/// The table column for one header, carrying its totals-row entry if any.
/// `formula` is the cell formula the totals row will hold, used as the custom
/// function where Excel's table has no named one.
pub fn column(
    header: &str,
    total: Option<(&TotalsCell, &str)>,
    label: Option<&str>,
) -> TableColumn {
    let mut column = TableColumn::new().set_header(header);
    if let Some((cell, formula)) = total {
        let function = match cell {
            TotalsCell::Aggregate("SUM") => TableFunction::Sum,
            TotalsCell::Aggregate("AVERAGE") => TableFunction::Average,
            TotalsCell::Aggregate("COUNT") => TableFunction::CountNumbers,
            TotalsCell::Aggregate("MIN") => TableFunction::Min,
            TotalsCell::Aggregate("MAX") => TableFunction::Max,
            TotalsCell::Aggregate("STDEV") => TableFunction::StdDev,
            _ => TableFunction::Custom(Formula::new(formula)),
        };
        column = column.set_total_function(function);
    }
    if let Some(label) = label {
        column = column.set_total_label(label);
    }
    column
}
