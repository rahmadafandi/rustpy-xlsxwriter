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

use crate::errors::xlsx_err;
use crate::options::{column_index, comparison, reject_unknown_keys, value_err, Cmp, COMPARISONS};

// Still the path other modules reach it by.

const TYPES: [&str; 6] = [
    "list",
    "whole_number",
    "decimal",
    "text_length",
    "custom",
    "any",
];

/// Every key a rule may carry: the union of [`type_keys`], checked first so
/// a misspelled key gets the full list.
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

/// The keys each rule type reads, besides `type`. One that a type does not
/// read would otherwise be dropped without a word: a `min` on a list, a
/// `criteria` on `any`.
fn type_keys(kind: &str) -> &'static [&'static str] {
    match kind {
        "list" => &[
            "values",
            "show_dropdown",
            "input_title",
            "input_message",
            "error_title",
            "error_message",
            "error_style",
            "ignore_blank",
        ],
        "whole_number" | "decimal" | "text_length" => &[
            "criteria",
            "value",
            "min",
            "max",
            "input_title",
            "input_message",
            "error_title",
            "error_message",
            "error_style",
            "ignore_blank",
        ],
        "custom" => &[
            "formula",
            "input_title",
            "input_message",
            "error_title",
            "error_message",
            "error_style",
            "ignore_blank",
        ],
        // Every entry is valid, so only the input prompt does anything.
        "any" => &["input_title", "input_message"],
        _ => &[],
    }
}

/// One column's rule. A custom formula is kept as text, since its `{row}`
/// is only known once the header row is.
struct Rule {
    column: String,
    validation: DataValidation,
    custom: Option<String>,
}

#[derive(Default)]
pub struct DataValidations(Vec<Rule>);

fn get<'py, T>(map: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    crate::options::opt_at(map, key, "data_validations")
}

fn need<'py, T>(map: &Bound<'py, PyDict>, key: &str, kind: &str) -> PyResult<T>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    get(map, key)?.ok_or_else(|| {
        value_err(format!(
            "data_validations: {an} '{kind}' rule needs '{key}'",
            an = crate::options::article(kind)
        ))
    })
}

/// Criteria and values, read once as `f64`.
///
/// The three numeric rule kinds differ only in the type they end up holding,
/// so the parsing happens here and each kind narrows the result itself —
/// which also gives a place to reject 2.5 for a whole-number rule instead of
/// quietly truncating it.
fn numeric_parts(map: &Bound<'_, PyDict>, kind: &str) -> PyResult<(Cmp, f64, f64)> {
    let criteria: String = need(map, "criteria", kind)?;
    let cmp = comparison(&criteria).ok_or_else(|| {
        value_err(format!(
            "data_validations: unknown criteria '{criteria}' for {an} '{kind}' rule \
             (expected {COMPARISONS})",
            an = crate::options::article(kind)
        ))
    })?;
    crate::options::unused(map, cmp, &criteria, "data_validations")?;
    let num = |key: &str| -> PyResult<f64> {
        let v: f64 =
            crate::options::opt_num_at(map, key, "data_validations")?.ok_or_else(|| {
                value_err(format!(
                    "data_validations: {an} '{kind}' rule needs '{key}'",
                    an = crate::options::article(kind)
                ))
            })?;
        // Written as text into the rule's formula, where NaN or inf is not a
        // number Excel can read.
        if !v.is_finite() {
            return Err(value_err(format!(
                "data_validations: '{key}' of {an} '{kind}' rule must be a finite number, not {v}",
                an = crate::options::article(kind)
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
                    "data_validations: 'min' ({min}) of {an} '{kind}' rule is above 'max' ({max})",
                    an = crate::options::article(kind)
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
            "data_validations: {an} '{kind}' rule needs whole numbers; got {v}",
            an = crate::options::article(kind)
        )));
    }
    // `as` saturates, so a value past i64 still fails the conversion.
    T::try_from(v as i64).map_err(|_| {
        value_err(format!(
            "data_validations: {an} '{kind}' rule takes {min} to {max}; got {v}",
            an = crate::options::article(kind)
        ))
    })
}

/// The messages and flags every rule type accepts.
fn decorate(mut dv: DataValidation, map: &Bound<'_, PyDict>) -> PyResult<DataValidation> {
    // Excel's limits, in UTF-16 units; the crate's own error names no key.
    let text = |key: &str, max: usize| -> PyResult<Option<String>> {
        let v = get::<String>(map, key)?;
        if let Some(len) = v.as_ref().map(|t| t.encode_utf16().count()) {
            if len > max {
                return Err(value_err(format!(
                    "data_validations: '{key}' is {len} characters; Excel allows {max}"
                )));
            }
        }
        Ok(v)
    };
    if let Some(v) = text("input_title", 32)? {
        dv = dv.set_input_title(v).map_err(xlsx_err)?;
    }
    if let Some(v) = text("input_message", 255)? {
        dv = dv.set_input_message(v).map_err(xlsx_err)?;
    }
    if let Some(v) = text("error_title", 32)? {
        dv = dv.set_error_title(v).map_err(xlsx_err)?;
    }
    if let Some(v) = text("error_message", 255)? {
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

fn parse_rule(map: &Bound<'_, PyDict>) -> PyResult<(DataValidation, Option<String>)> {
    reject_unknown_keys(map, "data_validations", &KEYS)?;
    let kind: String = get(map, "type")?
        .ok_or_else(|| value_err("data_validations: every rule needs 'type'".to_string()))?;
    if TYPES.contains(&kind.as_str()) {
        let used = type_keys(&kind);
        for key in map.keys().iter() {
            let name = crate::options::key_str(&key, "data_validations")?;
            if name != "type" && !used.contains(&name.as_str()) {
                return Err(value_err(format!(
                    "data_validations: {an} '{kind}' rule does not use '{name}' (it takes {})",
                    used.join(", "),
                    an = crate::options::article(&kind)
                )));
            }
        }
    }
    let dv = DataValidation::new();
    let mut custom = None;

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
            // Excel caps the inline list at 255 characters, counting the
            // commas and a doubled quote; the crate's error echoes the list.
            let len: usize = values
                .iter()
                .map(|v| v.encode_utf16().count() + v.matches('"').count())
                .sum::<usize>()
                + values.len()
                - 1;
            if len > 255 {
                return Err(value_err(format!(
                    "data_validations: the list's values are {len} characters long with \
                     their commas, past the 255 Excel allows in an inline list"
                )));
            }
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
            crate::formula::check_placeholders(
                &formula,
                crate::conditional_format::ROW_PLACEHOLDERS,
                "data_validations",
            )?;
            custom = Some(formula);
            // A placeholder rule until `apply` knows the row.
            dv.allow_any_value()
        }
        "any" => dv.allow_any_value(),
        other => {
            return Err(value_err(format!(
                "data_validations: unknown type '{other}' (expected one of {})",
                TYPES.join(", ")
            )))
        }
    };
    Ok((decorate(dv, map)?, custom))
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
            let (validation, custom) =
                parse_rule(rule).map_err(|e| crate::options::in_column(e, &column))?;
            out.push(Rule {
                column,
                validation,
                custom,
            });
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
        // No header at all (empty records): there is no column to check against.
        if headers.is_empty() {
            return Ok(());
        }
        let first = header_row + 1;
        let last = header_row + data_rows;

        let what = format!("data_validations on sheet '{}'", worksheet.name());
        for rule in &self.0 {
            let Some(idx) = column_index(headers, &rule.column, &what, py)? else {
                continue;
            };
            // Checked above for an unknown column, but there is no range.
            if data_rows == 0 {
                continue;
            }
            let col = idx as u16;
            let custom = rule.custom.as_ref().map(|f| {
                let filled = crate::conditional_format::fill_rows(f, first);
                rule.validation.clone().allow_custom(Formula::new(filled))
            });
            worksheet
                .add_data_validation(
                    first,
                    col,
                    last,
                    col,
                    custom.as_ref().unwrap_or(&rule.validation),
                )
                .map_err(xlsx_err)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::{type_keys, KEYS, TYPES};
    use std::collections::BTreeSet;

    #[test]
    fn keys_are_the_union_of_every_types_keys() {
        let mut union: BTreeSet<&str> = TYPES.iter().flat_map(|t| type_keys(t)).copied().collect();
        union.insert("type");
        assert_eq!(union, KEYS.iter().copied().collect());
    }
}
