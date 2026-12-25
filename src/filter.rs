//! Autofilter criteria, from `autofilter={column: condition}`.
//!
//! Excel does not run a saved filter when it opens a file: the rows that do
//! not match must already be hidden. The crate does that at save by reading
//! the cells back, which only a buffered sheet still holds, so a sheet with
//! criteria is written buffered, like one with a table.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyBool, PyDict, PyInt, PyString};
use rust_xlsxwriter::{FilterCondition, FilterCriteria};

use crate::excel_write::MAX_EXACT_INT;
use crate::options::{comparison, reject_unknown_keys, value_err, Cmp};
use crate::value_cascade::is_pandas_missing;

const KEYS: [&str; 4] = ["criteria", "value", "and", "or"];

/// One column's condition. `blanks` is set when it only picks blanks or
/// non-blanks, which the crate also matches against date and bool cells.
/// `text` is set when it compares with text in a way the crate gets wrong
/// for a number cell; see [`hides_numbers`]. `reps` is set when that text
/// came from `na_rep` or `inf_value` standing in for a missing value or an
/// infinity. `shows_blanks` is set when Excel's own filter would show a blank
/// cell, which the crate's hidden-row pass never does for a condition.
pub struct Filter {
    pub column: String,
    pub condition: FilterCondition,
    pub blanks: bool,
    pub text: bool,
    pub reps: bool,
    pub shows_blanks: bool,
}

/// What `autofilter` asked for: whether to add the buttons at all, and the
/// conditions by column name.
#[derive(Default)]
pub struct Autofilter {
    pub on: bool,
    pub conditions: Vec<Filter>,
}

fn criteria(name: &str, column: &str) -> PyResult<FilterCriteria> {
    Ok(match (comparison(name), name) {
        (Some(Cmp::EqualTo), _) => FilterCriteria::EqualTo,
        (Some(Cmp::NotEqualTo), _) => FilterCriteria::NotEqualTo,
        (Some(Cmp::GreaterThan), _) => FilterCriteria::GreaterThan,
        (Some(Cmp::GreaterThanOrEqualTo), _) => FilterCriteria::GreaterThanOrEqualTo,
        (Some(Cmp::LessThan), _) => FilterCriteria::LessThan,
        (Some(Cmp::LessThanOrEqualTo), _) => FilterCriteria::LessThanOrEqualTo,
        (_, "begins_with") => FilterCriteria::BeginsWith,
        (_, "does_not_begin_with") => FilterCriteria::DoesNotBeginWith,
        (_, "ends_with") => FilterCriteria::EndsWith,
        (_, "does_not_end_with") => FilterCriteria::DoesNotEndWith,
        (_, "contains") => FilterCriteria::Contains,
        (_, "does_not_contain") => FilterCriteria::DoesNotContain,
        (_, other) => {
            return Err(value_err(format!(
                "autofilter: unknown criteria '{other}' for '{column}' (expected ==, !=, >, \
                 >=, <, <=, begins_with, does_not_begin_with, ends_with, does_not_end_with, \
                 contains, does_not_contain)"
            )))
        }
    })
}

/// A string or a number; a bool or a date has no filter value Excel matches.
enum Value {
    Text(String),
    Number(f64),
}

fn value(item: &Bound<'_, PyAny>, column: &str) -> PyResult<Value> {
    if item.is_instance_of::<PyString>() {
        return Ok(Value::Text(item.extract()?));
    }
    // A bool, Python's or numpy's, would extract as a number. Any other
    // number, numpy's included, extracts as f64.
    if item.extract::<bool>().is_err() {
        // An int past 2^53 is written as its digits, so it is matched as text.
        if let Ok(n) = item.extract::<i128>() {
            return Ok(if n.unsigned_abs() <= MAX_EXACT_INT as u128 {
                Value::Number(n as f64)
            } else {
                Value::Text(n.to_string())
            });
        }
        if item.is_instance_of::<PyInt>() {
            return Ok(Value::Text(item.str()?.to_string()));
        }
        if let Ok(n) = item.extract::<f64>() {
            return Ok(Value::Number(n));
        }
    }
    Err(value_err(format!(
        "autofilter: '{column}' can filter only strings and numbers, not {item}"
    )))
}

/// None, NaN, `pd.NA` or `pd.NaT`: a cell written as `na_rep`.
fn is_missing(item: &Bound<'_, PyAny>) -> PyResult<bool> {
    Ok(item.is_none() || item.extract::<f64>().is_ok_and(f64::is_nan) || is_pandas_missing(item)?)
}

/// Whether a text filter value would hide number cells Excel shows. The crate
/// never matches a number cell against text, so only "equal to" a text no
/// number displays as is safe; non-blanks (`!= " "`) is not.
/// `is_str` is false for an int past 2^53, matched as its digits, which no
/// number cell displays.
fn hides_numbers(is_str: bool, text: &str, equal: bool) -> bool {
    !equal || is_str && text.trim().parse::<f64>().is_ok_and(f64::is_finite)
}

/// Whether Excel matches a blank cell against this criteria: it does for
/// the negative ones, unless the value is blank too (`!= " "` is Excel's
/// own "non-blanks").
fn matches_blank(criteria: FilterCriteria, raw: &Bound<'_, PyAny>) -> bool {
    matches!(
        criteria,
        FilterCriteria::NotEqualTo
            | FilterCriteria::DoesNotBeginWith
            | FilterCriteria::DoesNotEndWith
            | FilterCriteria::DoesNotContain
    ) && !raw.extract::<String>().is_ok_and(|s| s.trim().is_empty())
}

/// The condition, whether it compares with text (see [`hides_numbers`]),
/// whether that text is `inf_value`'s, and whether Excel matches a blank
/// cell against it.
fn add_custom(
    cond: FilterCondition,
    map: &Bound<'_, PyDict>,
    column: &str,
    inf_text: Option<&str>,
) -> PyResult<(FilterCondition, bool, bool, bool)> {
    reject_unknown_keys(map, "autofilter", &KEYS)?;
    let (Some(name), Some(raw)) = (map.get_item("criteria")?, map.get_item("value")?) else {
        return Err(value_err(format!(
            "autofilter: a condition for '{column}' needs 'criteria' and 'value'"
        )));
    };
    let name = name.extract::<String>().map_err(|_| {
        value_err(format!(
            "autofilter: the criteria for '{column}' must be a string, not {name}"
        ))
    })?;
    let criteria = criteria(&name, column)?;
    let equal = criteria == FilterCriteria::EqualTo;
    let blank = matches_blank(criteria, &raw);
    let (cond, text, reps) = match value(&raw, column)? {
        Value::Text(s) => {
            check_text(&s, criteria, column)?;
            let text = hides_numbers(raw.is_instance_of::<PyString>(), &s, equal);
            (cond.add_custom_filter(criteria, s.as_str()), text, false)
        }
        // An infinity is written as `inf_value`, so, as in a list, that text
        // is what its cells hold.
        Value::Number(n) if n.is_infinite() && inf_text.is_some() => {
            let reps = crate::excel_write::NumReps {
                na: None,
                inf: inf_text,
            };
            let t = reps.text_for(n).expect("inf_value is set");
            // A blank text is written as no cell, which a custom filter
            // never matches.
            if t.trim().is_empty() {
                return Err(value_err(format!(
                    "autofilter: the condition for '{column}' compares with {n}, but inf_value \
                     is blank, so an infinity is written as a blank cell; use a list with \
                     None to pick blanks"
                )));
            }
            check_text(&t, criteria, column)?;
            let text = hides_numbers(true, &t, equal);
            (cond.add_custom_filter(criteria, t.as_ref()), text, text)
        }
        Value::Number(n) if !n.is_finite() => {
            return Err(value_err(format!(
                "autofilter: the condition for '{column}' compares with {n}, which no cell \
                 holds; use a finite number, or a list with None to pick blanks"
            )))
        }
        // The crate matches a number cell only by value, so a text criteria
        // never matches one, whatever the filter value.
        Value::Number(n) => {
            let text = matches!(
                criteria,
                FilterCriteria::BeginsWith
                    | FilterCriteria::DoesNotBeginWith
                    | FilterCriteria::EndsWith
                    | FilterCriteria::DoesNotEndWith
                    | FilterCriteria::Contains
                    | FilterCriteria::DoesNotContain
            );
            (cond.add_custom_filter(criteria, n), text, false)
        }
    };
    Ok((cond, text, reps, blank))
}

/// Refuse a text the crate's hidden-row pass matches differently from Excel:
/// `*`, `?` and `~` are wildcards to Excel but literal to the crate, and the
/// crate trims the value, so a blank or space-padded one matches something
/// else. `!= " "` (non-blanks) is Excel's own form and is kept.
fn check_text(s: &str, criteria: FilterCriteria, column: &str) -> PyResult<()> {
    // Only the equality and text criteria take wildcards, not `>` and `<`.
    let wild = matches!(
        criteria,
        FilterCriteria::EqualTo | FilterCriteria::NotEqualTo
    );
    let text = matches!(
        criteria,
        FilterCriteria::BeginsWith
            | FilterCriteria::DoesNotBeginWith
            | FilterCriteria::EndsWith
            | FilterCriteria::DoesNotEndWith
            | FilterCriteria::Contains
            | FilterCriteria::DoesNotContain
    );
    if (wild || text) && s.contains(['*', '?', '~']) {
        let instead = if wild {
            "use begins_with, ends_with or contains, or a list of exact values"
        } else {
            "use a list of exact values"
        };
        return Err(value_err(format!(
            "autofilter: the condition for '{column}' has '*', '?' or '~' in {s:?}, which \
             Excel reads as wildcards, so the rows hidden in the file would not match \
             Excel's filter; {instead}"
        )));
    }
    let non_blanks = criteria == FilterCriteria::NotEqualTo && s == " ";
    if !non_blanks && (s.is_empty() || s.trim() != s) {
        return Err(value_err(format!(
            "autofilter: the condition for '{column}' compares with {s:?}, a blank or \
             space-padded text the file's hidden rows cannot match as Excel does; use a \
             list with None to pick blanks, or drop the spaces"
        )));
    }
    Ok(())
}

/// `{"criteria": "!=", "value": " "}`, Excel's own form of "non-blanks".
fn is_non_blanks(map: &Bound<'_, PyDict>) -> PyResult<bool> {
    let get = |k| -> PyResult<Option<String>> {
        Ok(map.get_item(k)?.and_then(|v| v.extract::<String>().ok()))
    };
    Ok(
        get("criteria")?.as_deref().and_then(comparison) == Some(Cmp::NotEqualTo)
            && get("value")?.as_deref() == Some(" ")
            && !map.contains("and")?
            && !map.contains("or")?,
    )
}

/// The condition, whether it only picks blanks or non-blanks, whether it
/// compares with text (see [`hides_numbers`]), whether that text is
/// `na_rep`'s or `inf_value`'s, and whether Excel shows a blank cell under
/// it.
fn condition(
    spec: &Bound<'_, PyAny>,
    column: &str,
    na_text: Option<&str>,
    inf_text: Option<&str>,
) -> PyResult<(FilterCondition, bool, bool, bool, bool)> {
    // Any sequence of values but a str, which would iterate by character.
    let list = if spec.is_instance_of::<PyDict>() || spec.is_instance_of::<PyString>() {
        None
    } else {
        spec.try_iter()
            .ok()
            .map(|it| it.collect::<PyResult<Vec<_>>>())
            .transpose()?
    };
    if let Some(list) = list {
        if list.is_empty() {
            return Err(value_err(format!(
                "autofilter: '{column}' has an empty list, which would hide every row"
            )));
        }
        let mut cond = FilterCondition::new();
        let mut blanks = true;
        let mut text = false;
        let mut reps = false;
        for item in list {
            cond = if is_missing(&item)? {
                // A missing value is written as `na_rep`, so that text is
                // what its cells hold. The crate takes a blank-looking one
                // as blank already.
                match na_text.filter(|t| !t.trim().is_empty()) {
                    Some(t) => {
                        reps |= hides_numbers(true, t, true);
                        cond.add_list_blanks_filter().add_list_filter(t)
                    }
                    None => cond.add_list_blanks_filter(),
                }
            } else {
                blanks = false;
                match value(&item, column)? {
                    Value::Text(s) => {
                        text |= hides_numbers(item.is_instance_of::<PyString>(), &s, true);
                        cond.add_list_filter(s.as_str())
                    }
                    // An infinity is written as `inf_value`, so, as for a
                    // missing value, that text is what its cells hold.
                    Value::Number(n) if n.is_infinite() => {
                        let num_reps = crate::excel_write::NumReps {
                            na: None,
                            inf: inf_text,
                        };
                        let Some(t) = num_reps.text_for(n) else {
                            return Err(value_err(format!(
                                "autofilter: '{column}' lists {n}, but without inf_value an \
                                 infinity is written as a blank cell; set inf_value, or use \
                                 None to pick blanks"
                            )));
                        };
                        // A blank text is written as no cell.
                        if t.trim().is_empty() {
                            cond.add_list_blanks_filter()
                        } else {
                            reps |= hides_numbers(true, &t, true);
                            cond.add_list_filter(t.as_ref())
                        }
                    }
                    Value::Number(n) => cond.add_list_filter(n),
                }
            };
        }
        return Ok((cond, blanks, text || reps, reps, false));
    }

    let map = spec.cast::<PyDict>().map_err(|_| {
        value_err(format!(
            "autofilter: '{column}' must be a list of values or a condition dict"
        ))
    })?;
    let blanks = is_non_blanks(map)?;
    let (mut cond, text, reps, blank) = add_custom(FilterCondition::new(), map, column, inf_text)?;
    let (and, or) = (map.get_item("and")?, map.get_item("or")?);
    let (second, or) = match (and, or) {
        (Some(_), Some(_)) => {
            return Err(value_err(format!(
                "autofilter: a condition for '{column}' takes 'and' or 'or', not both"
            )))
        }
        (Some(second), None) => (second, false),
        (None, Some(second)) => {
            cond = cond.add_custom_boolean_or();
            (second, true)
        }
        (None, None) => return Ok((cond, blanks, text, reps, blank)),
    };
    let second = second.cast::<PyDict>().map_err(|_| {
        value_err(format!(
            "autofilter: the second condition for '{column}' must be a dict"
        ))
    })?;
    if second.contains("and")? || second.contains("or")? {
        return Err(value_err(format!(
            "autofilter: Excel allows at most two conditions per column, and '{column}' has more"
        )));
    }
    let (cond, second_text, second_reps, second_blank) =
        add_custom(cond, second, column, inf_text)?;
    let shows_blanks = if or {
        blank || second_blank
    } else {
        blank && second_blank
    };
    Ok((
        cond,
        false,
        text || second_text,
        reps || second_reps,
        shows_blanks,
    ))
}

/// Columns that got a date, time or bool cell, and columns that got a
/// number cell. The crate's hidden-row pass compares only numbers, text and
/// blanks, so a condition on the first kind hides those rows unless it only
/// picks blanks or non-blanks; and it never matches a number against text.
/// [`crate::layout::SheetLayout::apply_autofilter`] refuses both. Tracked
/// only when the sheet has conditions. Columns that got a blank cell are
/// tracked too: the crate hides a blank row under any condition but
/// non-blanks, where Excel shows it under a negative one.
#[derive(Default)]
pub struct Unfilterable {
    on: bool,
    cols: std::cell::RefCell<std::collections::HashSet<u16>>,
    numbers: std::cell::RefCell<std::collections::HashSet<u16>>,
    blanks: std::cell::RefCell<std::collections::HashSet<u16>>,
}

impl Unfilterable {
    pub fn new(on: bool) -> Self {
        Self {
            on,
            ..Default::default()
        }
    }

    pub fn mark(&self, col: u16) {
        if self.on {
            self.cols.borrow_mut().insert(col);
        }
    }

    pub fn mark_number(&self, col: u16) {
        if self.on {
            self.numbers.borrow_mut().insert(col);
        }
    }

    pub fn mark_blank(&self, col: u16) {
        if self.on {
            self.blanks.borrow_mut().insert(col);
        }
    }

    pub fn on(&self) -> bool {
        self.on
    }

    /// Mark the Arrow columns, in written order, whose type is a date, time
    /// or bool, a dictionary of one included. Numbers are marked as they are
    /// written: a numeric column can get no number cell, when all its values
    /// are missing, NaN, or ints past 2^53, which go in as text.
    pub fn mark_schema(&self, schema: &arrow_schema::Schema, indices: Option<&[usize]>) {
        use arrow_schema::DataType as T;
        let fields = schema.fields();
        let picked: Vec<usize> = match indices {
            Some(ix) => ix.to_vec(),
            None => (0..fields.len()).collect(),
        };
        for (col, i) in picked.into_iter().enumerate() {
            let mut dt = fields[i].data_type();
            if let T::Dictionary(_, value) = dt {
                dt = value;
            }
            if matches!(
                dt,
                T::Boolean | T::Date32 | T::Date64 | T::Timestamp(..) | T::Time32(_) | T::Time64(_)
            ) {
                self.mark(col as u16);
            }
        }
    }

    pub fn has(&self, col: usize) -> bool {
        self.cols.borrow().contains(&(col as u16))
    }

    pub fn has_numbers(&self, col: usize) -> bool {
        self.numbers.borrow().contains(&(col as u16))
    }

    pub fn has_blanks(&self, col: usize) -> bool {
        self.blanks.borrow().contains(&(col as u16))
    }
}

/// Parse `autofilter`: `True`/`False`, or a dict of column name to a list of
/// values (`None` or NaN for blanks, and for `na_text` when set; an infinity
/// for `inf_text`) or a condition.
pub fn parse(
    spec: Option<&Bound<'_, PyAny>>,
    na_text: Option<&str>,
    inf_text: Option<&str>,
) -> PyResult<Autofilter> {
    let Some(spec) = spec else {
        return Ok(Autofilter::default());
    };
    if spec.is_instance_of::<PyBool>() {
        return Ok(Autofilter {
            on: spec.extract()?,
            conditions: Vec::new(),
        });
    }
    let map = spec.cast::<PyDict>().map_err(|_| {
        value_err("autofilter must be True or a dict of {column name: condition}".into())
    })?;
    let mut conditions = Vec::new();
    for (key, value) in map.iter() {
        let column: String = key
            .extract()
            .map_err(|_| value_err("autofilter keys must be column names".into()))?;
        let (condition, blanks, text, reps, shows_blanks) =
            condition(&value, &column, na_text, inf_text)?;
        conditions.push(Filter {
            column,
            condition,
            blanks,
            text,
            reps,
            shows_blanks,
        });
    }
    Ok(Autofilter {
        on: true,
        conditions,
    })
}
