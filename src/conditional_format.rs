//! Conditional formatting, parsed from a `conditional_formats` mapping.
//!
//! Rules are given per column name and applied to that column's data rows —
//! never the header — which means the range is only known once the last row
//! has been written. So, like the autofilter and the totals row, these are
//! applied after the data rather than in [`crate::layout::SheetLayout::apply`].
//! That is safe under constant-memory mode: a conditional format is worksheet
//! metadata written at save time, not a cell write, so no flushed row is
//! revisited.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{
    ConditionalFormat2ColorScale, ConditionalFormat3ColorScale, ConditionalFormatAverage,
    ConditionalFormatAverageRule, ConditionalFormatBlank, ConditionalFormatCell,
    ConditionalFormatCellRule, ConditionalFormatCustomIcon, ConditionalFormatDataBar,
    ConditionalFormatDataBarAxisPosition, ConditionalFormatDataBarDirection, ConditionalFormatDate,
    ConditionalFormatDateRule, ConditionalFormatDuplicate, ConditionalFormatError,
    ConditionalFormatFormula, ConditionalFormatIconSet, ConditionalFormatIconType,
    ConditionalFormatText, ConditionalFormatTextRule, ConditionalFormatTop,
    ConditionalFormatTopRule, ConditionalFormatType, Format as XlsxFormat, Formula, Worksheet,
};

use crate::format::parse_color;
use crate::options::{column_index, comparison, reject_unknown_keys, value_err, Cmp, COMPARISONS};

/// Every key a rule may carry, across every type: the union of
/// [`type_keys`], checked first so a misspelled key gets the full list.
const KEYS: [&str; 25] = [
    "type",
    "criteria",
    "value",
    "min",
    "max",
    "format",
    "color",
    "bar_only",
    "min_color",
    "mid_color",
    "max_color",
    "border_color",
    "negative_color",
    "negative_border_color",
    "axis_color",
    "axis_position",
    "direction",
    "solid",
    "border",
    "classic",
    "icons",
    "thresholds",
    "threshold_type",
    "reverse",
    "icons_only",
];

const TYPES: [&str; 16] = [
    "cell",
    "data_bar",
    "2_color_scale",
    "3_color_scale",
    "icon_set",
    "text",
    "top",
    "average",
    "duplicate",
    "unique",
    "blank",
    "no_blanks",
    "error",
    "no_errors",
    "formula",
    "date",
];

/// Icon sets by the name Excel's menu gives them, with how many icons each has.
const ICON_SETS: [(&str, ConditionalFormatIconType, usize); 20] = [
    ("3arrows", ConditionalFormatIconType::ThreeArrows, 3),
    ("3arrowsgray", ConditionalFormatIconType::ThreeArrowsGray, 3),
    ("3flags", ConditionalFormatIconType::ThreeFlags, 3),
    (
        "3trafficlights",
        ConditionalFormatIconType::ThreeTrafficLights,
        3,
    ),
    (
        "3trafficlightswithrim",
        ConditionalFormatIconType::ThreeTrafficLightsWithRim,
        3,
    ),
    ("3signs", ConditionalFormatIconType::ThreeSigns, 3),
    (
        "3symbolscircled",
        ConditionalFormatIconType::ThreeSymbolsCircled,
        3,
    ),
    ("3symbols", ConditionalFormatIconType::ThreeSymbols, 3),
    ("3stars", ConditionalFormatIconType::ThreeStars, 3),
    ("3triangles", ConditionalFormatIconType::ThreeTriangles, 3),
    ("4arrows", ConditionalFormatIconType::FourArrows, 4),
    ("4arrowsgray", ConditionalFormatIconType::FourArrowsGray, 4),
    ("4redtoblack", ConditionalFormatIconType::FourRedToBlack, 4),
    ("4histograms", ConditionalFormatIconType::FourHistograms, 4),
    (
        "4trafficlights",
        ConditionalFormatIconType::FourTrafficLights,
        4,
    ),
    ("5arrows", ConditionalFormatIconType::FiveArrows, 5),
    ("5arrowsgray", ConditionalFormatIconType::FiveArrowsGray, 5),
    ("5histograms", ConditionalFormatIconType::FiveHistograms, 5),
    ("5quadrants", ConditionalFormatIconType::FiveQuadrants, 5),
    ("5boxes", ConditionalFormatIconType::FiveBoxes, 5),
];

/// One parsed rule, ready to hand to `add_conditional_format`.
///
/// The crate's rule types do not share an object-safe trait, so they are held
/// as an enum rather than a `Box<dyn ConditionalFormat>`.
pub enum Rule {
    Cell(ConditionalFormatCell),
    DataBar(ConditionalFormatDataBar),
    TwoColor(ConditionalFormat2ColorScale),
    ThreeColor(ConditionalFormat3ColorScale),
    Text(ConditionalFormatText),
    Top(ConditionalFormatTop),
    Average(ConditionalFormatAverage),
    Duplicate(ConditionalFormatDuplicate),
    /// The rule, and its formula thresholds, whose `{row}` is only known
    /// once the header row is.
    IconSet(ConditionalFormatIconSet, Vec<String>),
    Blank(ConditionalFormatBlank),
    Error(ConditionalFormatError),
    /// The formula's text and format: its `{row}` is only known once the
    /// header row is.
    Formula(String, Option<XlsxFormat>),
    Date(ConditionalFormatDate),
}

/// The placeholders a rule formula takes, both the first data row: Excel
/// reads the formula as written for the range's top-left cell.
pub const ROW_PLACEHOLDERS: &[&str] = &["row", "first"];

/// Fill [`ROW_PLACEHOLDERS`] with `first`, the 0-based first data row.
pub fn fill_rows(formula: &str, first: u32) -> String {
    let row = (first + 1).to_string();
    crate::formula::fill_placeholders(formula, &[("row", &row), ("first", &row)])
}

/// Rules for one column, by header name.
#[derive(Default)]
pub struct ConditionalFormats(Vec<(String, Rule)>);

/// Read an optional key, naming it when its value has the wrong type.
fn get<'py, T>(map: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    crate::options::opt_at(map, key, "conditional_formats")
}

/// [`get`] for a number, refusing a bool.
fn get_num<'py, T>(map: &Bound<'py, PyDict>, key: &str) -> PyResult<Option<T>>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    crate::options::opt_num_at(map, key, "conditional_formats")
}

fn need<'py, T>(map: &Bound<'py, PyDict>, key: &str, kind: &str) -> PyResult<T>
where
    T: for<'a> FromPyObject<'a, 'py>,
    for<'a> <T as FromPyObject<'a, 'py>>::Error: Into<PyErr>,
{
    get(map, key)?.ok_or_else(|| {
        value_err(format!(
            "conditional_formats: {an} '{kind}' rule needs '{key}'",
            an = crate::options::article(kind)
        ))
    })
}

/// A number written into the rule's formula as text, where NaN or inf is not
/// a number Excel can read.
fn finite(v: f64, key: &str) -> PyResult<f64> {
    if v.is_finite() {
        Ok(v)
    } else {
        Err(value_err(format!(
            "conditional_formats: '{key}' must be a finite number, not {v}"
        )))
    }
}

fn format_of(map: &Bound<'_, PyDict>) -> PyResult<Option<XlsxFormat>> {
    Ok(get::<crate::format::Format>(map, "format")?.map(|f| f.inner))
}

fn color_of(map: &Bound<'_, PyDict>, key: &str) -> PyResult<Option<rust_xlsxwriter::Color>> {
    match get::<String>(map, key)? {
        Some(s) => Ok(Some(parse_color(&s).map_err(|e| {
            value_err(format!(
                "conditional_formats: '{key}': {}",
                crate::options::message(&e)
            ))
        })?)),
        None => Ok(None),
    }
}

/// The keys each rule type reads, besides `type`. One that a type does not
/// read would otherwise be dropped without a word: a `format` on a data bar,
/// a `min` on a colour scale.
fn type_keys(kind: &str) -> &'static [&'static str] {
    match kind {
        "cell" => &["criteria", "value", "min", "max", "format"],
        "text" | "top" => &["criteria", "value", "format"],
        "average" | "date" => &["criteria", "format"],
        "formula" => &["value", "format"],
        "duplicate" | "unique" | "blank" | "no_blanks" | "error" | "no_errors" => &["format"],
        "data_bar" => &[
            "color",
            "border_color",
            "negative_color",
            "negative_border_color",
            "axis_color",
            "axis_position",
            "direction",
            "solid",
            "border",
            "bar_only",
            "classic",
        ],
        "2_color_scale" => &["min_color", "max_color"],
        "3_color_scale" => &["min_color", "mid_color", "max_color"],
        "icon_set" => &[
            "icons",
            "thresholds",
            "threshold_type",
            "reverse",
            "icons_only",
        ],
        _ => &[],
    }
}

/// Comparison values are numeric. A text comparison is the `text` type,
/// which has its own Excel rule rather than a string shoved through this one.
fn cell_rule(map: &Bound<'_, PyDict>) -> PyResult<ConditionalFormatCellRule<f64>> {
    let criteria: String = need(map, "criteria", "cell")?;
    let cmp = comparison(&criteria).ok_or_else(|| {
        value_err(format!(
            "conditional_formats: unknown criteria '{criteria}' for a 'cell' rule \
             (expected {COMPARISONS})"
        ))
    })?;
    crate::options::unused(map, cmp, &criteria, "conditional_formats")?;
    let num = |key: &str| -> PyResult<f64> {
        let v = get_num(map, key)?.ok_or_else(|| {
            value_err(format!("conditional_formats: a 'cell' rule needs '{key}'"))
        })?;
        finite(v, key)
    };
    let range = || -> PyResult<(f64, f64)> {
        let (min, max) = (num("min")?, num("max")?);
        // As in data validation: no value is between, so the rule would
        // match nothing or everything.
        if min > max {
            return Err(value_err(format!(
                "conditional_formats: 'min' ({min}) of a 'cell' rule is above 'max' ({max})"
            )));
        }
        Ok((min, max))
    };
    Ok(match cmp {
        Cmp::Between => {
            let (min, max) = range()?;
            ConditionalFormatCellRule::Between(min, max)
        }
        Cmp::NotBetween => {
            let (min, max) = range()?;
            ConditionalFormatCellRule::NotBetween(min, max)
        }
        Cmp::EqualTo => ConditionalFormatCellRule::EqualTo(num("value")?),
        Cmp::NotEqualTo => ConditionalFormatCellRule::NotEqualTo(num("value")?),
        Cmp::GreaterThan => ConditionalFormatCellRule::GreaterThan(num("value")?),
        Cmp::GreaterThanOrEqualTo => ConditionalFormatCellRule::GreaterThanOrEqualTo(num("value")?),
        Cmp::LessThan => ConditionalFormatCellRule::LessThan(num("value")?),
        Cmp::LessThanOrEqualTo => ConditionalFormatCellRule::LessThanOrEqualTo(num("value")?),
    })
}

fn text_rule(map: &Bound<'_, PyDict>) -> PyResult<ConditionalFormatTextRule> {
    let criteria: String = need(map, "criteria", "text")?;
    let value: String = need(map, "value", "text")?;
    // It goes into the rule's formula as a text constant, which Excel limits.
    let units = value.encode_utf16().count();
    if units > 255 {
        return Err(value_err(format!(
            "conditional_formats: a 'text' rule's value is {units} characters long, past \
             the 255 Excel allows in a formula"
        )));
    }
    Ok(match criteria.as_str() {
        "contains" => ConditionalFormatTextRule::Contains(value),
        "does_not_contain" => ConditionalFormatTextRule::DoesNotContain(value),
        "begins_with" => ConditionalFormatTextRule::BeginsWith(value),
        "ends_with" => ConditionalFormatTextRule::EndsWith(value),
        other => {
            return Err(value_err(format!(
                "conditional_formats: unknown criteria '{other}' for a 'text' rule \
                 (expected contains, does_not_contain, begins_with, ends_with)"
            )))
        }
    })
}

fn top_rule(map: &Bound<'_, PyDict>) -> PyResult<ConditionalFormatTopRule> {
    let criteria = get(map, "criteria")?.unwrap_or_else(|| "top".to_string());
    let n: u16 = get_num(map, "value")?.unwrap_or(10);
    if !matches!(
        criteria.as_str(),
        "top" | "bottom" | "top_percent" | "bottom_percent"
    ) {
        return Err(value_err(format!(
            "conditional_formats: unknown criteria '{criteria}' for a 'top' rule \
             (expected top, bottom, top_percent, bottom_percent)"
        )));
    }
    // Excel's ranges, which the crate checks only once there are rows.
    let max = if criteria.ends_with("_percent") {
        100
    } else {
        1000
    };
    if !(1..=max).contains(&n) {
        return Err(value_err(format!(
            "conditional_formats: a '{criteria}' rule's value must be 1 to {max}, not {n}"
        )));
    }
    Ok(match criteria.as_str() {
        "top" => ConditionalFormatTopRule::Top(n),
        "bottom" => ConditionalFormatTopRule::Bottom(n),
        "top_percent" => ConditionalFormatTopRule::TopPercent(n),
        _ => ConditionalFormatTopRule::BottomPercent(n),
    })
}

fn average_rule(map: &Bound<'_, PyDict>) -> PyResult<ConditionalFormatAverageRule> {
    let criteria = get(map, "criteria")?.unwrap_or_else(|| "above".to_string());
    Ok(match criteria.as_str() {
        "above" => ConditionalFormatAverageRule::AboveAverage,
        "below" => ConditionalFormatAverageRule::BelowAverage,
        "equal_or_above" => ConditionalFormatAverageRule::EqualOrAboveAverage,
        "equal_or_below" => ConditionalFormatAverageRule::EqualOrBelowAverage,
        other => {
            return Err(value_err(format!(
                "conditional_formats: unknown criteria '{other}' for an 'average' rule \
                 (expected above, below, equal_or_above, equal_or_below)"
            )))
        }
    })
}

/// `"3_traffic_lights"`, `"3 Traffic Lights"` and `"three_traffic_lights"`
/// all reduce to `3trafficlights`.
fn icon_key(name: &str) -> String {
    let squashed: String = name
        .to_ascii_lowercase()
        .chars()
        .filter(|c| c.is_ascii_alphanumeric())
        .collect();
    for (word, digit) in [("three", "3"), ("four", "4"), ("five", "5")] {
        if let Some(rest) = squashed.strip_prefix(word) {
            return format!("{digit}{rest}");
        }
    }
    squashed
}

/// The icon set rule, and its formula thresholds still holding their row
/// placeholders (empty unless `threshold_type` is `formula`).
fn icon_set(map: &Bound<'_, PyDict>) -> PyResult<(ConditionalFormatIconSet, Vec<String>)> {
    let name: String = need(map, "icons", "icon_set")?;
    let key = icon_key(&name);
    let (_, kind, count) = ICON_SETS
        .iter()
        .find(|(k, _, _)| *k == key)
        .ok_or_else(|| {
            value_err(format!(
                "conditional_formats: unknown icon set '{name}' (for example 3_arrows, \
                 3_traffic_lights, 3_flags, 3_stars, 4_arrows, 4_red_to_black, 5_arrows, \
                 5_quadrants, 5_boxes)"
            ))
        })?;
    let mut rule = ConditionalFormatIconSet::new().set_icon_type(*kind);
    let mut formulas = Vec::new();

    let threshold_type: Option<String> = get(map, "threshold_type")?;
    let thresholds: Option<Bound<'_, PyAny>> = get(map, "thresholds")?;
    if threshold_type.is_some() && thresholds.is_none() {
        return Err(value_err(
            "conditional_formats: 'threshold_type' applies to 'thresholds', and this \
             icon_set rule has none"
                .to_string(),
        ));
    }
    if let Some(thresholds) = thresholds {
        let kind_name = threshold_type.unwrap_or_else(|| "percent".to_string());
        let wrong_type = |e: PyErr| {
            value_err(format!(
                "conditional_formats: 'thresholds' has the wrong type: {}",
                crate::options::message(&e)
            ))
        };
        let value_type = match kind_name.as_str() {
            "percent" => ConditionalFormatType::Percent,
            "number" => ConditionalFormatType::Number,
            "percentile" => ConditionalFormatType::Percentile,
            "formula" => ConditionalFormatType::Formula,
            other => {
                return Err(value_err(format!(
                    "conditional_formats: unknown threshold_type '{other}' \
                     (expected percent, number, percentile, formula)"
                )))
            }
        };
        let values: Vec<Bound<'_, PyAny>> = thresholds
            .try_iter()
            .map_err(wrong_type)?
            .collect::<PyResult<_>>()?;
        if values.len() != count - 1 {
            return Err(value_err(format!(
                "conditional_formats: {name} has {count} icons, so it takes {} thresholds, \
                 not {}: one for where each icon after the first begins",
                count - 1,
                values.len()
            )));
        }
        // The first icon covers everything below the first threshold. The
        // crate writes it as ">= 0%" whatever it is given, as Excel does.
        let mut icons = vec![ConditionalFormatCustomIcon::new().set_rule(value_type, 0)];
        for value in &values {
            let icon = if value_type == ConditionalFormatType::Formula {
                let text: String = value.extract().map_err(wrong_type)?;
                crate::formula::check_formula(&text, "conditional_formats")?;
                crate::formula::check_placeholders(&text, ROW_PLACEHOLDERS, "conditional_formats")?;
                formulas.push(text.clone());
                ConditionalFormatCustomIcon::new().set_rule(value_type, Formula::new(text))
            } else {
                let n = finite(
                    crate::options::num_as(value, "thresholds", "conditional_formats")?,
                    "thresholds",
                )?;
                let bounded = matches!(
                    value_type,
                    ConditionalFormatType::Percent | ConditionalFormatType::Percentile
                );
                if bounded && !(0.0..=100.0).contains(&n) {
                    return Err(value_err(format!(
                        "conditional_formats: a {kind_name} threshold must be 0 to 100, not {n}"
                    )));
                }
                ConditionalFormatCustomIcon::new().set_rule(value_type, n)
            };
            icons.push(icon);
        }
        rule = rule.set_icons(&icons);
    }
    if let Some(v) = get::<bool>(map, "reverse")? {
        rule = rule.reverse_icons(v);
    }
    if let Some(v) = get::<bool>(map, "icons_only")? {
        rule = rule.show_icons_only(v);
    }
    Ok((rule, formulas))
}

fn data_bar(map: &Bound<'_, PyDict>) -> PyResult<ConditionalFormatDataBar> {
    let mut r = ConditionalFormatDataBar::new();
    if let Some(c) = color_of(map, "color")? {
        r = r.set_fill_color(c);
    }
    if let Some(c) = color_of(map, "border_color")? {
        r = r.set_border_color(c);
    }
    if let Some(c) = color_of(map, "negative_color")? {
        r = r.set_negative_fill_color(c);
    }
    if let Some(c) = color_of(map, "negative_border_color")? {
        r = r.set_negative_border_color(c);
    }
    if let Some(c) = color_of(map, "axis_color")? {
        r = r.set_axis_color(c);
    }
    if let Some(name) = get::<String>(map, "axis_position")? {
        r = r.set_axis_position(match name.as_str() {
            "automatic" => ConditionalFormatDataBarAxisPosition::Automatic,
            "midpoint" => ConditionalFormatDataBarAxisPosition::Midpoint,
            "none" => ConditionalFormatDataBarAxisPosition::None,
            other => {
                return Err(value_err(format!(
                    "conditional_formats: unknown axis_position '{other}' \
                     (expected automatic, midpoint, none)"
                )))
            }
        });
    }
    if let Some(name) = get::<String>(map, "direction")? {
        r = r.set_direction(match name.as_str() {
            "context" => ConditionalFormatDataBarDirection::Context,
            "left_to_right" => ConditionalFormatDataBarDirection::LeftToRight,
            "right_to_left" => ConditionalFormatDataBarDirection::RightToLeft,
            other => {
                return Err(value_err(format!(
                    "conditional_formats: unknown direction '{other}' \
                     (expected context, left_to_right, right_to_left)"
                )))
            }
        });
    }
    if let Some(v) = get::<bool>(map, "solid")? {
        r = r.set_solid_fill(v);
    }
    if let Some(v) = get::<bool>(map, "border")? {
        r = r.set_border_off(!v);
    }
    if let Some(v) = get::<bool>(map, "bar_only")? {
        r = r.set_bar_only(v);
    }
    if let Some(v) = get::<bool>(map, "classic")? {
        if v {
            r = r.use_classic_style();
        }
    }
    Ok(r)
}

fn date_rule(map: &Bound<'_, PyDict>) -> PyResult<ConditionalFormatDateRule> {
    let criteria: String = need(map, "criteria", "date")?;
    Ok(match criteria.as_str() {
        "yesterday" => ConditionalFormatDateRule::Yesterday,
        "today" => ConditionalFormatDateRule::Today,
        "tomorrow" => ConditionalFormatDateRule::Tomorrow,
        "last_7_days" => ConditionalFormatDateRule::Last7Days,
        "last_week" => ConditionalFormatDateRule::LastWeek,
        "this_week" => ConditionalFormatDateRule::ThisWeek,
        "next_week" => ConditionalFormatDateRule::NextWeek,
        "last_month" => ConditionalFormatDateRule::LastMonth,
        "this_month" => ConditionalFormatDateRule::ThisMonth,
        "next_month" => ConditionalFormatDateRule::NextMonth,
        other => {
            return Err(value_err(format!(
                "conditional_formats: unknown criteria '{other}' for a 'date' rule \
                 (expected yesterday, today, tomorrow, last_7_days, last_week, this_week, \
                 next_week, last_month, this_month, next_month)"
            )))
        }
    })
}

fn parse_rule(map: &Bound<'_, PyDict>) -> PyResult<Rule> {
    reject_unknown_keys(map, "conditional_formats", &KEYS)?;
    let kind: String = get(map, "type")?
        .ok_or_else(|| value_err("conditional_formats: every rule needs 'type'".to_string()))?;
    if TYPES.contains(&kind.as_str()) {
        let used = type_keys(&kind);
        for key in map.keys().iter() {
            let name = crate::options::key_str(&key, "conditional_formats")?;
            if name != "type" && !used.contains(&name.as_str()) {
                return Err(value_err(format!(
                    "conditional_formats: {an} '{kind}' rule does not use '{name}' (it takes {})",
                    used.join(", "),
                    an = crate::options::article(&kind)
                )));
            }
        }
    }
    let fmt = format_of(map)?;

    Ok(match kind.as_str() {
        "cell" => {
            let mut r = ConditionalFormatCell::new().set_rule(cell_rule(map)?);
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Cell(r)
        }
        "data_bar" => Rule::DataBar(data_bar(map)?),
        "icon_set" => {
            let (r, formulas) = icon_set(map)?;
            Rule::IconSet(r, formulas)
        }
        "blank" | "no_blanks" => {
            let mut r = ConditionalFormatBlank::new();
            if kind == "no_blanks" {
                r = r.invert();
            }
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Blank(r)
        }
        "error" | "no_errors" => {
            let mut r = ConditionalFormatError::new();
            if kind == "no_errors" {
                r = r.invert();
            }
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Error(r)
        }
        "formula" => {
            let formula: String = need(map, "value", "formula")?;
            crate::formula::check_formula(&formula, "conditional_formats")?;
            crate::formula::check_placeholders(&formula, ROW_PLACEHOLDERS, "conditional_formats")?;
            Rule::Formula(formula, fmt)
        }
        "date" => {
            let mut r = ConditionalFormatDate::new().set_rule(date_rule(map)?);
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Date(r)
        }
        "2_color_scale" => {
            let mut r = ConditionalFormat2ColorScale::new();
            if let Some(c) = color_of(map, "min_color")? {
                r = r.set_minimum_color(c);
            }
            if let Some(c) = color_of(map, "max_color")? {
                r = r.set_maximum_color(c);
            }
            Rule::TwoColor(r)
        }
        "3_color_scale" => {
            let mut r = ConditionalFormat3ColorScale::new();
            if let Some(c) = color_of(map, "min_color")? {
                r = r.set_minimum_color(c);
            }
            if let Some(c) = color_of(map, "mid_color")? {
                r = r.set_midpoint_color(c);
            }
            if let Some(c) = color_of(map, "max_color")? {
                r = r.set_maximum_color(c);
            }
            Rule::ThreeColor(r)
        }
        "text" => {
            let mut r = ConditionalFormatText::new().set_rule(text_rule(map)?);
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Text(r)
        }
        "top" => {
            let mut r = ConditionalFormatTop::new().set_rule(top_rule(map)?);
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Top(r)
        }
        "average" => {
            let mut r = ConditionalFormatAverage::new().set_rule(average_rule(map)?);
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Average(r)
        }
        "duplicate" | "unique" => {
            let mut r = ConditionalFormatDuplicate::new();
            if kind == "unique" {
                r = r.invert();
            }
            if let Some(f) = fmt {
                r = r.set_format(f);
            }
            Rule::Duplicate(r)
        }
        other => {
            return Err(value_err(format!(
                "conditional_formats: unknown type '{other}' (expected one of {})",
                TYPES.join(", ")
            )))
        }
    })
}

impl ConditionalFormats {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(ConditionalFormats(out));
        };
        let map = spec.cast::<PyDict>().map_err(|_| {
            value_err("conditional_formats must be a dict keyed by column name".to_string())
        })?;

        for (key, value) in map.iter() {
            let column = crate::options::key_str(&key, "conditional_formats")?;
            let parse_rule = |rule: &Bound<'_, PyDict>| {
                parse_rule(rule).map_err(|e| crate::options::in_column(e, &column))
            };
            // One rule, or several stacked on the same column.
            let rules = match value.cast::<PyDict>() {
                Ok(single) => vec![parse_rule(single)?],
                Err(_) => {
                    let mut many = Vec::new();
                    for item in value.try_iter().map_err(|_| {
                        value_err(format!(
                            "conditional_formats: '{column}' must be a rule dict or a list of them"
                        ))
                    })? {
                        let item = item?;
                        let rule = item.cast::<PyDict>().map_err(|_| {
                            value_err(format!(
                                "conditional_formats: every rule for '{column}' must be a dict"
                            ))
                        })?;
                        many.push(parse_rule(rule)?);
                    }
                    many
                }
            };
            for rule in rules {
                out.push((column.clone(), rule));
            }
        }
        Ok(ConditionalFormats(out))
    }

    /// Apply every rule to its column's data rows.
    ///
    /// An unknown column name warns and is skipped, matching `column_formats`:
    /// a rule that cannot be placed costs some shading, not the export.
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

        let what = format!("conditional_formats on sheet '{}'", worksheet.name());
        for (column, rule) in &self.0 {
            let Some(idx) = column_index(headers, column, &what, py)? else {
                continue;
            };
            // Checked above for an unknown column, but there is no range.
            if data_rows == 0 {
                continue;
            }
            let col = idx as u16;
            match rule {
                Rule::Cell(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::DataBar(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::TwoColor(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::ThreeColor(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Text(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Top(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Average(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Duplicate(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::IconSet(r, formulas) if !formulas.is_empty() => {
                    let mut icons = vec![ConditionalFormatCustomIcon::new()
                        .set_rule(ConditionalFormatType::Formula, 0)];
                    for f in formulas {
                        icons.push(ConditionalFormatCustomIcon::new().set_rule(
                            ConditionalFormatType::Formula,
                            Formula::new(fill_rows(f, first)),
                        ));
                    }
                    let r = r.clone().set_icons(&icons);
                    worksheet.add_conditional_format(first, col, last, col, &r)
                }
                Rule::IconSet(r, _) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Blank(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Error(r) => worksheet.add_conditional_format(first, col, last, col, r),
                Rule::Formula(formula, fmt) => {
                    let mut r = ConditionalFormatFormula::new()
                        .set_rule(fill_rows(formula, first).as_str());
                    if let Some(f) = fmt {
                        r = r.set_format(f.clone());
                    }
                    worksheet.add_conditional_format(first, col, last, col, &r)
                }
                Rule::Date(r) => worksheet.add_conditional_format(first, col, last, col, r),
            }
            .map_err(|e| {
                crate::options::value_err(format!("conditional_formats['{column}']: {e}"))
            })?;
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
