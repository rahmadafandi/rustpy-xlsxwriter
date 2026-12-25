//! Formula columns and the totals row.
//!
//! Both write Excel formulas derived from the data's shape rather than from
//! its values: a computed column appends one formula per row, a totals row
//! appends one per column beneath it. They share the aggregate vocabulary and
//! the structural check, so they live together.

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{Format, Worksheet};

use crate::errors::xlsx_err;
use crate::options::value_err;

/// A computed column: a header and a formula template appended after the data
/// columns. `{row}` is replaced with the current row's 1-based sheet row and
/// `{first}` with the first data row.
///
/// There is deliberately no `{last}`: these cells are written while the data is
/// still streaming, so the final row is not yet known. Use `totals_row` for
/// anything spanning the whole column — that runs after the last row.
///
/// The formula text is passed to `rust_xlsxwriter` verbatim, so anything Excel
/// accepts works — nested calls, `SUMIFS`, cross-sheet references, and the 161
/// functions the crate rewrites with an `_xlfn.` prefix or as a dynamic array.
/// Only the structure is checked, by [`formula_problem`]; function names and
/// semantics are Excel's business.
pub struct FormulaColumn {
    pub header: String,
    pub template: Vec<Piece>,
}

impl FormulaColumn {
    /// Substitute the row placeholders for one data row.
    pub fn render(&self, row: u32, first: u32) -> String {
        fill(
            &self.template,
            &[("row", &row.to_string()), ("first", &first.to_string())],
        )
    }
}

/// [`formula_problem`] as the `ValueError` for option `what`.
pub fn check_formula(formula: &str, what: &str) -> PyResult<()> {
    match formula_problem(formula) {
        Some(problem) => Err(value_err(format!(
            "{what}: the formula looks malformed: {problem}. Formula: {formula}"
        ))),
        None => Ok(()),
    }
}

/// What [`scan`] found left open at the end of a formula.
#[derive(PartialEq, Eq)]
enum Open {
    Nothing,
    Double,
    Single,
    Bracket,
}

/// Each character of `formula` with its byte offset and whether it is
/// structure rather than text.
///
/// Excel quotes strings with `"` (a literal quote inside is doubled) and wraps
/// sheet names containing spaces or punctuation in `'`. Parentheses or braces
/// inside either are text, not structure: `='Sheet (1)'!A1` is valid. Inside a
/// structured reference's brackets (`[@[Item '#]]`) neither quote opens
/// anything: `'` escapes the next character and `"` is text.
fn scan(formula: &str) -> (Vec<(usize, char, bool)>, Open) {
    let chars: Vec<(usize, char)> = formula.char_indices().collect();
    let mut out = Vec::with_capacity(chars.len());
    let mut in_double = false;
    let mut in_single = false;
    let mut brackets: u32 = 0;
    let mut i = 0;
    while i < chars.len() {
        let (at, c) = chars[i];
        let mut text = |i: usize| out.push((chars[i].0, chars[i].1, false));
        if brackets > 0 {
            text(i);
            match c {
                '\'' if i + 1 < chars.len() => {
                    i += 1;
                    text(i);
                }
                '[' => brackets += 1,
                ']' => brackets -= 1,
                _ => {}
            }
        } else if in_double {
            text(i);
            if c == '"' {
                if chars.get(i + 1).map(|x| x.1) == Some('"') {
                    i += 1; // an escaped quote inside a string
                    text(i);
                } else {
                    in_double = false;
                }
            }
        } else if in_single {
            text(i);
            if c == '\'' {
                in_single = false;
            }
        } else {
            match c {
                '[' => brackets = 1,
                '"' => in_double = true,
                '\'' => in_single = true,
                _ => {}
            }
            out.push((at, c, !matches!(c, '[' | '"' | '\'')));
        }
        i += 1;
    }
    let open = if brackets > 0 {
        Open::Bracket
    } else if in_double {
        Open::Double
    } else if in_single {
        Open::Single
    } else {
        Open::Nothing
    };
    (out, open)
}

/// Structural check on a formula: balanced parentheses and quotes, and some
/// content after the `=`.
///
/// Deliberately *not* a function-name check. A malformed formula does not
/// corrupt the file — every case tested opens fine and shows `#NAME?`/`#VALUE!`
/// in the cell — so the only thing validation buys is catching a typo earlier.
/// That makes a false positive strictly worse than a false negative: rejecting
/// a formula Excel would have accepted blocks real work, while letting one
/// through costs an error value in one cell. Function names cannot be checked
/// safely — `LAMBDA`/`LET` bind their own names, workbooks carry user-defined
/// functions, and Excel keeps adding to the list.
///
/// Returns the problem description, or `None` when the formula looks sound.
pub fn formula_problem(formula: &str) -> Option<String> {
    let body = formula.strip_prefix('=').unwrap_or(formula);
    if body.trim().is_empty() {
        return Some("it is empty".to_string());
    }

    let (chars, open) = scan(body);
    let (mut depth, mut braces): (i32, i32) = (0, 0);
    for (_, c, plain) in chars {
        match c {
            '(' if plain => depth += 1,
            ')' if plain => {
                depth -= 1;
                if depth < 0 {
                    return Some("it closes a parenthesis that was never opened".to_string());
                }
            }
            '{' if plain => braces += 1,
            '}' if plain => {
                braces -= 1;
                if braces < 0 {
                    return Some("it closes a brace that was never opened".to_string());
                }
            }
            _ => {}
        }
    }

    match open {
        Open::Double => return Some("a double quote is left open".to_string()),
        Open::Single => return Some("a single quote is left open".to_string()),
        Open::Bracket => return Some("a bracket is left open".to_string()),
        Open::Nothing => {}
    }
    if braces > 0 {
        return Some("a brace is left open".to_string());
    }
    if depth > 0 {
        return Some(format!(
            "{depth} {} left unclosed",
            if depth == 1 {
                "parenthesis is"
            } else {
                "parentheses are"
            }
        ));
    }
    None
}

/// A formula split at its `{name}` placeholders.
#[derive(Debug, PartialEq)]
pub enum Piece {
    Text(String),
    Slot(String),
}

/// Split `formula` into text and `{name}` placeholders.
///
/// Only identifier-shaped tokens in the formula's structure count, so an array
/// constant (`{1,2}`, `{TRUE}`) and braces inside a string literal, a quoted
/// sheet name or a structured reference are text.
pub fn pieces(formula: &str) -> Vec<Piece> {
    let (chars, _) = scan(formula);
    let mut out = Vec::new();
    let mut text_from = 0;
    let mut i = 0;
    while i < chars.len() {
        let (at, c, plain) = chars[i];
        if c == '{' && plain {
            let close = chars[i + 1..].iter().position(|x| x.1 == '}' || !x.2);
            if let Some(n) = close.filter(|&n| chars[i + 1 + n].1 == '}') {
                let name = &formula[at + 1..chars[i + 1 + n].0];
                let ident = name.starts_with(|c: char| c.is_ascii_alphabetic() || c == '_')
                    && name.chars().all(|c| c.is_ascii_alphanumeric() || c == '_');
                let constant =
                    name.eq_ignore_ascii_case("true") || name.eq_ignore_ascii_case("false");
                if ident && !constant {
                    if at > text_from {
                        out.push(Piece::Text(formula[text_from..at].to_string()));
                    }
                    out.push(Piece::Slot(name.to_string()));
                    i += n + 2;
                    text_from = chars.get(i).map_or(formula.len(), |x| x.0);
                    continue;
                }
            }
        }
        i += 1;
    }
    if text_from < formula.len() {
        out.push(Piece::Text(formula[text_from..].to_string()));
    }
    out
}

/// Join `pieces` back into a formula, each slot named in `values` replaced
/// by its value and any other left as written.
pub fn fill(pieces: &[Piece], values: &[(&str, &str)]) -> String {
    let mut out = String::new();
    for piece in pieces {
        match piece {
            Piece::Text(t) => out.push_str(t),
            Piece::Slot(name) => match values.iter().find(|(k, _)| k == name) {
                Some((_, v)) => out.push_str(v),
                None => {
                    out.push('{');
                    out.push_str(name);
                    out.push('}');
                }
            },
        }
    }
    out
}

/// [`fill`] on a formula not yet split.
pub fn fill_placeholders(formula: &str, values: &[(&str, &str)]) -> String {
    fill(&pieces(formula), values)
}

/// The first `{name}` placeholder in `formula` that is not in `allowed`.
pub fn unknown_placeholder(formula: &str, allowed: &[&str]) -> Option<String> {
    pieces(formula).into_iter().find_map(|p| match p {
        Piece::Slot(name) if !allowed.contains(&name.as_str()) => Some(format!("{{{name}}}")),
        _ => None,
    })
}

/// [`unknown_placeholder`] as the `ValueError` for option `what`.
pub fn check_placeholders(formula: &str, allowed: &[&str], what: &str) -> PyResult<()> {
    match unknown_placeholder(formula, allowed) {
        Some(token) => {
            let supported = allowed
                .iter()
                .map(|a| format!("{{{a}}}"))
                .collect::<Vec<_>>()
                .join(", ");
            Err(value_err(format!(
                "{what}: unknown placeholder '{token}' (supported here: {supported}). \
                 Formula: {formula}"
            )))
        }
        None => Ok(()),
    }
}

/// Refuse a `{name}` placeholder in a formula `what` that fills none, rather
/// than write it literally.
pub fn check_no_placeholders(formula: &str, what: &str) -> PyResult<()> {
    match unknown_placeholder(formula, &[]) {
        Some(token) => Err(value_err(format!(
            "{what}: placeholder '{token}' is not filled here; placeholders are filled only in \
             formula_columns, totals_row, conditional_formats and data_validations. \
             Formula: {formula}"
        ))),
        None => Ok(()),
    }
}

/// Read `formula_columns` — an ordered `{header: formula}` mapping.
pub fn resolve_formula_columns(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Vec<FormulaColumn>> {
    let Some(spec) = spec else {
        return Ok(Vec::new());
    };
    let dict = spec
        .cast::<PyDict>()
        .map_err(|_| value_err("formula_columns must be a dict of {header: formula}".into()))?;
    let mut out = Vec::with_capacity(dict.len());
    for (key, val) in dict.iter() {
        let header = crate::options::key_str(&key, "formula_columns")?;
        let template: String = val.extract().map_err(|_| {
            value_err(format!(
                "formula_columns['{header}'] must be a formula string"
            ))
        })?;
        if template.trim().is_empty() {
            return Err(value_err(format!("formula_columns['{header}'] is empty")));
        }
        // Placeholders expand to digits, so the structure is already final.
        check_formula(&template, &format!("formula_columns['{header}']"))?;
        let pieces = pieces(&template);
        if pieces.contains(&Piece::Slot("last".into())) {
            return Err(value_err(format!(
                "formula_columns['{header}'] uses {{last}}, but the last data row is not \
known while rows are still streaming. Use totals_row for a whole-column formula, \
or {{row}} for a per-row one."
            )));
        }
        check_placeholders(
            &template,
            &["row", "first"],
            &format!("formula_columns['{header}']"),
        )?;
        out.push(FormulaColumn {
            header,
            template: pieces,
        });
    }
    Ok(out)
}

/// Append the formula columns' headers after the data columns', refusing one
/// that repeats a data column's name.
///
/// Every option keyed by column name (`column_formats`, `column_widths`,
/// `url_columns`, conditional formats, …) would match both columns, so a
/// duplicate header makes them all ambiguous.
pub fn append_formula_headers(
    headers: &mut Vec<String>,
    formula_cols: &[FormulaColumn],
) -> PyResult<()> {
    for fc in formula_cols {
        if headers.contains(&fc.header) {
            return Err(value_err(format!(
                "formula_columns: '{}' is already a data column. Two columns with one header \
                 make every option keyed by column name ambiguous; give the formula column \
                 another name.",
                fc.header
            )));
        }
    }
    headers.extend(formula_cols.iter().map(|fc| fc.header.clone()));
    Ok(())
}

/// Write the formula cells for one data row, starting at `first_col`.
pub fn write_formula_row(
    worksheet: &mut Worksheet,
    columns: &[FormulaColumn],
    first_col: u16,
    row: u32,
    first_data_row: u32,
    fmts: &[Option<&Format>],
) -> PyResult<()> {
    for (offset, column) in columns.iter().enumerate() {
        // A1 notation is 1-based.
        let formula = column.render(row + 1, first_data_row + 1);
        let col = first_col + offset as u16;
        match fmts.get(offset).copied().flatten() {
            Some(f) => worksheet
                .write_formula_with_format(row, col, formula.as_str(), f)
                .map_err(xlsx_err)?,
            None => worksheet
                .write_formula(row, col, formula.as_str())
                .map_err(xlsx_err)?,
        };
    }
    Ok(())
}

/// What to write in one totals cell.
pub enum TotalsCell {
    /// A named aggregate, expanded to `=FUNC(range)` over the column.
    Aggregate(&'static str),
    /// A caller-supplied formula. `{col}` is the column letter, `{first}` and
    /// `{last}` the first and last data rows — all known by the time the totals
    /// row is written.
    Formula(String),
}

/// Map an aggregate name to its Excel function.
pub fn excel_function(name: &str) -> Option<&'static str> {
    match name.to_ascii_lowercase().as_str() {
        "sum" => Some("SUM"),
        "average" | "avg" | "mean" => Some("AVERAGE"),
        "count" => Some("COUNT"),
        "min" => Some("MIN"),
        "max" => Some("MAX"),
        "product" => Some("PRODUCT"),
        "stdev" => Some("STDEV"),
        _ => None,
    }
}
