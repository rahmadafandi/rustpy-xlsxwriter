//! Data validation, parsed from a `data_validations` mapping.
//!
//! Rules are given per column and cover that column's data rows, so — like
//! the conditional formats — they are applied after the data, once the row
//! count is known. The common case by a wide margin is a dropdown:
//! `{"status": {"type": "list", "values": ["open", "closed"]}}`.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{
    DataValidation, DataValidationErrorStyle, DataValidationRule, Formula, Worksheet,
};

use crate::options::{column_index, reject_unknown_keys, value_err};
use crate::worksheet::xlsx_err;

const TYPES: [&str; 6] = [
    "list",
    "whole_number",
    "decimal",
    "text_length",
    "custom",
    "any",
];

const CRITERIA: &str = "==, !=, >, >=, <, <=, between, not_between";

/// Every key a rule may carry, across all six types.
///
/// Checked as one set rather than per type: a `value` on a `list` rule is
/// a harmless leftover, while a misspelled key is a mistake either way.
const KEYS: [&str; 14] = [
    "type",
    "criteria",
    "value",
    "min",
    "max",
    "values",
    "formula",
    "input_title",
    "input_message",
    "error_title",
    "error_message",
    "error_style",
    "show_dropdown",
    "ignore_blank",
];

#[derive(Default)]
pub struct DataValidations(Vec<(String, DataValidation)>);

/// Read an optional key, as a `ValueError` naming the key when its value has
/// the wrong type rather than pyo3's bare `TypeError`.
pub fn typed<'py, T>(map: &Bound<'py, PyDict>, key: &str, what: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    match map.get_item(key)? {
        Some(v) => crate::options::extract_as(&v, key, what).map(Some),
        None => Ok(None),
    }
}

/// Refuse a bool where a number is meant: `True` would pass as the int 1.
pub fn not_bool(map: &Bound<'_, PyDict>, key: &str, what: &str) -> PyResult<()> {
    match map.get_item(key)? {
        Some(v) if v.extract::<bool>().is_ok() => Err(value_err(format!(
            "{what}: '{key}' must be a number, not {v}"
        ))),
        _ => Ok(()),
    }
}

/// Refuse the keys a rule's `criteria` does not read, which would otherwise
/// be dropped without a word: `min` under `>`, `value` under `between`.
pub fn unused(map: &Bound<'_, PyDict>, criteria: &str, what: &str) -> PyResult<()> {
    let ignored: &[&str] = if matches!(criteria, "between" | "not_between") {
        &["value"]
    } else {
        &["min", "max"]
    };
    for key in ignored {
        if map.contains(*key)? {
            return Err(value_err(format!(
                "{what}: '{key}' is not used with criteria '{criteria}'"
            )));
        }
    }
    Ok(())
}

/// An error's message without its type name, to wrap in another.
pub fn message(err: &PyErr) -> String {
    Python::attach(|py| err.value(py).to_string())
}

/// Add the column a rule belongs to, so a bad value can be found.
pub fn in_column(err: PyErr, column: &str) -> PyErr {
    if Python::attach(|py| err.is_instance_of::<pyo3::exceptions::PyValueError>(py)) {
        value_err(format!("{} (column '{column}')", message(&err)))
    } else {
        err
    }
}

fn get<'py, T>(map: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    typed(map, key, "data_validations")
}

fn need<'py, T>(map: &Bound<'py, PyDict>, key: &str, kind: &str) -> PyResult<T>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    get(map, key)?
        .ok_or_else(|| value_err(format!("data_validations: a '{kind}' rule needs '{key}'")))
}

/// The comparison a numeric rule uses, before its values are narrowed.
#[derive(Clone, Copy)]
enum Cmp {
    EqualTo,
    NotEqualTo,
    GreaterThan,
    GreaterThanOrEqualTo,
    LessThan,
    LessThanOrEqualTo,
    Between,
    NotBetween,
}

/// Criteria and values, read once as `f64`.
///
/// The three numeric rule kinds differ only in the type they end up holding,
/// so the parsing happens here and each kind narrows the result itself —
/// which also gives a place to reject 2.5 for a whole-number rule instead of
/// quietly truncating it.
fn numeric_parts(map: &Bound<'_, PyDict>, kind: &str) -> PyResult<(Cmp, f64, f64)> {
    let criteria: String = need(map, "criteria", kind)?;
    let cmp = match criteria.as_str() {
        "==" | "equal_to" => Cmp::EqualTo,
        "!=" | "not_equal_to" => Cmp::NotEqualTo,
        ">" | "greater_than" => Cmp::GreaterThan,
        ">=" => Cmp::GreaterThanOrEqualTo,
        "<" | "less_than" => Cmp::LessThan,
        "<=" => Cmp::LessThanOrEqualTo,
        "between" => Cmp::Between,
        "not_between" => Cmp::NotBetween,
        other => {
            return Err(value_err(format!(
                "data_validations: unknown criteria '{other}' for a '{kind}' rule \
                 (expected {CRITERIA})"
            )))
        }
    };
    unused(map, &criteria, "data_validations")?;
    let num = |key: &str| -> PyResult<f64> {
        not_bool(map, key, "data_validations")?;
        let v: f64 = need(map, key, kind)?;
        // Written as text into the rule's formula, where NaN or inf is not a
        // number Excel can read.
        if !v.is_finite() {
            return Err(value_err(format!(
                "data_validations: '{key}' of a '{kind}' rule must be a finite number, not {v}"
            )));
        }
        Ok(v)
    };
    match cmp {
        Cmp::Between | Cmp::NotBetween => {
            let (min, max) = (num("min")?, num("max")?);
            // Excel refuses such a rule in its own dialog: no value is
            // between, so it would reject or accept every entry.
            if min > max {
                return Err(value_err(format!(
                    "data_validations: 'min' ({min}) of a '{kind}' rule is above 'max' ({max})"
                )));
            }
            Ok((cmp, min, max))
        }
        _ => {
            let v = num("value")?;
            Ok((cmp, v, v))
        }
    }
}

fn build_rule<T: rust_xlsxwriter::IntoDataValidationValue>(
    cmp: Cmp,
    a: T,
    b: T,
) -> DataValidationRule<T> {
    match cmp {
        Cmp::EqualTo => DataValidationRule::EqualTo(a),
        Cmp::NotEqualTo => DataValidationRule::NotEqualTo(a),
        Cmp::GreaterThan => DataValidationRule::GreaterThan(a),
        Cmp::GreaterThanOrEqualTo => DataValidationRule::GreaterThanOrEqualTo(a),
        Cmp::LessThan => DataValidationRule::LessThan(a),
        Cmp::LessThanOrEqualTo => DataValidationRule::LessThanOrEqualTo(a),
        Cmp::Between => DataValidationRule::Between(a, b),
        Cmp::NotBetween => DataValidationRule::NotBetween(a, b),
    }
}

/// Narrow to the rule's integer type, refusing a fraction or a value out of
/// its range rather than truncating or wrapping it.
fn whole<T>(v: f64, kind: &str, min: T, max: T) -> PyResult<T>
where
    T: TryFrom<i64> + std::fmt::Display,
{
    if v.fract() != 0.0 {
        return Err(value_err(format!(
            "data_validations: a '{kind}' rule needs whole numbers; got {v}"
        )));
    }
    // `as` saturates, so a value past i64 still fails the conversion.
    T::try_from(v as i64).map_err(|_| {
        value_err(format!(
            "data_validations: a '{kind}' rule takes {min} to {max}; got {v}"
        ))
    })
}

/// The messages and flags every rule type accepts.
fn decorate(mut dv: DataValidation, map: &Bound<'_, PyDict>) -> PyResult<DataValidation> {
    if let Some(v) = get::<String>(map, "input_title")? {
        dv = dv.set_input_title(v).map_err(xlsx_err)?;
    }
    if let Some(v) = get::<String>(map, "input_message")? {
        dv = dv.set_input_message(v).map_err(xlsx_err)?;
    }
    if let Some(v) = get::<String>(map, "error_title")? {
        dv = dv.set_error_title(v).map_err(xlsx_err)?;
    }
    if let Some(v) = get::<String>(map, "error_message")? {
        dv = dv.set_error_message(v).map_err(xlsx_err)?;
    }
    if let Some(name) = get::<String>(map, "error_style")? {
        dv = dv.set_error_style(match name.as_str() {
            "stop" => DataValidationErrorStyle::Stop,
            "warning" => DataValidationErrorStyle::Warning,
            "information" => DataValidationErrorStyle::Information,
            other => {
                return Err(value_err(format!(
                    "data_validations: unknown error_style '{other}' \
                     (expected stop, warning, information)"
                )))
            }
        });
    }
    if let Some(v) = get::<bool>(map, "ignore_blank")? {
        dv = dv.ignore_blank(v);
    }
    if let Some(v) = get::<bool>(map, "show_dropdown")? {
        dv = dv.show_dropdown(v);
    }
    Ok(dv)
}

fn parse_rule(map: &Bound<'_, PyDict>) -> PyResult<DataValidation> {
    reject_unknown_keys(map, "data_validations", &KEYS)?;
    let kind: String = need(map, "type", "data validation")?;
    let dv = DataValidation::new();

    let dv = match kind.as_str() {
        "list" => {
            let values: Bound<'_, PyAny> = need(map, "values", "list")?;
            let values: Vec<String> = values.extract().map_err(|_| {
                value_err(
                    "data_validations: a 'list' rule needs 'values' as a list of strings"
                        .to_string(),
                )
            })?;
            if values.is_empty() {
                return Err(value_err(
                    "data_validations: a 'list' rule needs at least one value".to_string(),
                ));
            }
            // The inline list is comma-separated with no escape, so "a,b"
            // would become two items.
            if let Some(v) = values.iter().find(|v| v.contains(',')) {
                return Err(value_err(format!(
                    "data_validations: list value '{v}' contains a comma, which Excel \
                     would split into two dropdown items"
                )));
            }
            // Excel caps the inline list at 255 characters including
            // separators; the crate reports that rather than writing a file
            // Excel will refuse to open.
            dv.allow_list_strings(&values).map_err(xlsx_err)?
        }
        "whole_number" => {
            let (cmp, a, b) = numeric_parts(map, "whole_number")?;
            dv.allow_whole_number(build_rule(
                cmp,
                whole(a, "whole_number", i32::MIN, i32::MAX)?,
                whole(b, "whole_number", i32::MIN, i32::MAX)?,
            ))
        }
        "decimal" => {
            let (cmp, a, b) = numeric_parts(map, "decimal")?;
            dv.allow_decimal_number(build_rule(cmp, a, b))
        }
        "text_length" => {
            let (cmp, a, b) = numeric_parts(map, "text_length")?;
            dv.allow_text_length(build_rule(
                cmp,
                whole(a, "text_length", u32::MIN, u32::MAX)?,
                whole(b, "text_length", u32::MIN, u32::MAX)?,
            ))
        }
        "custom" => {
            let formula: String = need(map, "formula", "custom")?;
            crate::formula::check_formula(&formula, "data_validations")?;
            dv.allow_custom(Formula::new(formula))
        }
        "any" => dv.allow_any_value(),
        other => {
            return Err(value_err(format!(
                "data_validations: unknown type '{other}' (expected one of {})",
                TYPES.join(", ")
            )))
        }
    };
    decorate(dv, map)
}

impl DataValidations {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(DataValidations(out));
        };
        let map = spec.cast::<PyDict>().map_err(|_| {
            value_err("data_validations must be a dict keyed by column name".to_string())
        })?;

        for (key, value) in map.iter() {
            let column = crate::options::key_str(&key, "data_validations")?;
            let rule = value.cast::<PyDict>().map_err(|_| {
                value_err(format!(
                    "data_validations: the rule for '{column}' must be a dict"
                ))
            })?;
            let rule = parse_rule(rule).map_err(|e| in_column(e, &column))?;
            out.push((column, rule));
        }
        Ok(DataValidations(out))
    }

    /// An unknown column warns and is skipped, like the other column-keyed
    /// options: a missing dropdown is not worth failing an export over.
    pub fn apply(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        header_row: u32,
        data_rows: u32,
        py: Python,
    ) -> PyResult<()> {
        if self.0.is_empty() || data_rows == 0 {
            return Ok(());
        }
        let first = header_row + 1;
        let last = header_row + data_rows;

        for (column, validation) in &self.0 {
            let Some(idx) = column_index(headers, column, "data_validations", py)? else {
                continue;
            };
            let col = idx as u16;
            worksheet
                .add_data_validation(first, col, last, col, validation)
                .map_err(xlsx_err)?;
        }
        Ok(())
    }
}
