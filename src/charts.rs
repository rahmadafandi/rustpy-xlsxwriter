//! Charts anchored to a cell, parsed from a `charts` list.
//!
//! Series are named by column, like everything else keyed by column here, and
//! cover that column's data rows — so the ranges are only known once the rows
//! have been written, and these are applied after the data.
//!
//! ```python
//! charts=[{"type": "column", "series": ["q1", "q2"], "categories": "region"}]
//! ```
//!
//! By default the chart lands just to the right of the data rather than on top
//! of it, which is the only placement that is right more often than not.

use std::collections::HashMap;

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict, PyString};
use rust_xlsxwriter::{
    Chart, ChartErrorBars, ChartErrorBarsType, ChartFormat, ChartLine, ChartMarker,
    ChartMarkerType, ChartSolidFill, ChartTrendline, ChartTrendlineType, ChartType, Color,
    Worksheet,
};

use crate::errors::xlsx_err;
use crate::options::{
    color_at, extract_as, key_str, opt_at, opt_num_at, reject_unknown_keys, value_err,
};

const SERIES_KEYS: [&str; 7] = [
    "values",
    "name",
    "color",
    "point_colors",
    "trendline",
    "error_bars",
    "secondary_axis",
];

const TRENDLINE_KEYS: [&str; 6] = ["type", "order", "period", "name", "equation", "r_squared"];

const ERROR_BAR_KEYS: [&str; 2] = ["type", "value"];

const KEYS: [&str; 13] = [
    "type",
    "series",
    "categories",
    "row",
    "col",
    "title",
    "x_axis",
    "y_axis",
    "y2_axis",
    "width",
    "height",
    "style",
    "legend",
];

const TYPES: [&str; 20] = [
    "area",
    "area_stacked",
    "area_percent_stacked",
    "bar",
    "bar_stacked",
    "bar_percent_stacked",
    "column",
    "column_stacked",
    "column_percent_stacked",
    "doughnut",
    "line",
    "line_stacked",
    "line_percent_stacked",
    "pie",
    "radar",
    "radar_with_markers",
    "radar_filled",
    "scatter",
    "scatter_smooth",
    "stock",
];

fn chart_type(name: &str) -> PyResult<ChartType> {
    Ok(match name {
        "area" => ChartType::Area,
        "area_stacked" => ChartType::AreaStacked,
        "area_percent_stacked" => ChartType::AreaPercentStacked,
        "bar" => ChartType::Bar,
        "bar_stacked" => ChartType::BarStacked,
        "bar_percent_stacked" => ChartType::BarPercentStacked,
        "column" => ChartType::Column,
        "column_stacked" => ChartType::ColumnStacked,
        "column_percent_stacked" => ChartType::ColumnPercentStacked,
        "doughnut" => ChartType::Doughnut,
        "line" => ChartType::Line,
        "line_stacked" => ChartType::LineStacked,
        "line_percent_stacked" => ChartType::LinePercentStacked,
        "pie" => ChartType::Pie,
        "radar" => ChartType::Radar,
        "radar_with_markers" => ChartType::RadarWithMarkers,
        "radar_filled" => ChartType::RadarFilled,
        "scatter" => ChartType::Scatter,
        "scatter_smooth" => ChartType::ScatterSmooth,
        "stock" => ChartType::Stock,
        other => {
            return Err(value_err(format!(
                "charts: unknown type '{other}' (expected one of {})",
                TYPES.join(", ")
            )))
        }
    })
}

/// One series: the column it reads, and the name to show for it.
#[derive(Default)]
struct Series {
    column: String,
    /// `None` links the series name to the column's header cell, so Excel
    /// shows whatever the header says.
    name: Option<String>,
    color: Option<Color>,
    point_colors: Vec<Color>,
    trendline: Option<ChartTrendline>,
    error_bars: Option<ChartErrorBars>,
    secondary_axis: bool,
}

/// `"linear"`, or a dict with `type` and the rest of [`TRENDLINE_KEYS`].
fn trendline(value: &Bound<'_, PyAny>, at: &str) -> PyResult<ChartTrendline> {
    let map = value.cast::<PyDict>().ok();
    if let Some(map) = map {
        reject_unknown_keys(map, &format!("{at} trendline"), &TRENDLINE_KEYS)?;
    }
    let kind: String = match map {
        Some(m) => m
            .get_item("type")?
            .ok_or_else(|| value_err(format!("{at}: a trendline dict needs 'type'")))
            .and_then(|v| extract_as(&v, "type", &format!("{at} trendline")))?,
        None => value
            .extract()
            .map_err(|_| value_err(format!("{at}: 'trendline' must be a type name or a dict")))?,
    };
    let get = |key: &str| -> PyResult<Option<Bound<'_, PyAny>>> {
        match map {
            Some(m) => m.get_item(key),
            None => Ok(None),
        }
    };
    // Excel's limits, which the crate checks only once the chart is
    // inserted; said here, before any row is written.
    let number = |key: &str, max: u8| -> PyResult<u8> {
        let n: i64 = match map {
            Some(m) => opt_num_at(m, key, &format!("{at} trendline"))?,
            None => None,
        }
        .unwrap_or(2);
        if !(2..=i64::from(max)).contains(&n) {
            return Err(value_err(format!(
                "{at}: trendline '{key}' must be 2 to {max}, not {n}"
            )));
        }
        Ok(n as u8)
    };
    // Each only sizes its own kind; on another it would do nothing.
    for (key, owner) in [("order", "polynomial"), ("period", "moving_average")] {
        if kind != owner && get(key)?.is_some() {
            return Err(value_err(format!(
                "{at}: trendline '{key}' only applies to '{owner}', not '{kind}'"
            )));
        }
    }
    let trend = match kind.as_str() {
        "linear" => ChartTrendlineType::Linear,
        "exponential" => ChartTrendlineType::Exponential,
        "logarithmic" => ChartTrendlineType::Logarithmic,
        "power" => ChartTrendlineType::Power,
        "polynomial" => ChartTrendlineType::Polynomial(number("order", 6)?),
        "moving_average" => ChartTrendlineType::MovingAverage(number("period", 255)?),
        other => {
            return Err(value_err(format!(
                "{at}: unknown trendline '{other}' (expected linear, exponential, \
                 logarithmic, power, polynomial or moving_average)"
            )))
        }
    };
    let mut out = ChartTrendline::new();
    out.set_type(trend);
    let what = format!("{at} trendline");
    if let Some(v) = get("name")? {
        out.set_name(extract_as::<String>(&v, "name", &what)?);
    }
    if let Some(v) = get("equation")? {
        out.display_equation(extract_as(&v, "equation", &what)?);
    }
    if let Some(v) = get("r_squared")? {
        out.display_r_squared(extract_as(&v, "r_squared", &what)?);
    }
    Ok(out)
}

/// `"std_err"`, or `{"type": ..., "value": ...}` for the kinds with a size.
fn error_bars(value: &Bound<'_, PyAny>, at: &str) -> PyResult<ChartErrorBars> {
    let map = value.cast::<PyDict>().ok();
    if let Some(map) = map {
        reject_unknown_keys(map, &format!("{at} error_bars"), &ERROR_BAR_KEYS)?;
    }
    let (kind, size): (String, Option<f64>) = match map {
        Some(m) => (
            m.get_item("type")?
                .ok_or_else(|| value_err(format!("{at}: an error_bars dict needs 'type'")))
                .and_then(|v| extract_as(&v, "type", &format!("{at} error_bars")))?,
            opt_num_at(m, "value", &format!("{at} error_bars"))?,
        ),
        None => (
            value.extract().map_err(|_| {
                value_err(format!("{at}: 'error_bars' must be a type name or a dict"))
            })?,
            None,
        ),
    };
    // Excel's limits: a fixed size above 0, the others 0 or more. The crate
    // only prints to stderr past them and falls back to standard error.
    let sized = |default: f64, min_exclusive: bool| -> PyResult<f64> {
        let v = size.unwrap_or(default);
        if !v.is_finite() || v < 0.0 || (min_exclusive && v == 0.0) {
            let bound = if min_exclusive {
                "above 0"
            } else {
                "0 or more"
            };
            return Err(value_err(format!(
                "{at}: error_bars 'value' must be a finite number {bound}, not {v}"
            )));
        }
        Ok(v)
    };
    let kind = match kind.as_str() {
        "fixed" => {
            if size.is_none() {
                return Err(value_err(format!(
                    "{at}: 'fixed' error bars need a 'value'"
                )));
            }
            ChartErrorBarsType::FixedValue(sized(0.0, true)?)
        }
        "percent" => ChartErrorBarsType::Percentage(sized(5.0, false)?),
        "std_dev" => ChartErrorBarsType::StandardDeviation(sized(1.0, false)?),
        "std_err" => {
            if size.is_some() {
                return Err(value_err(format!(
                    "{at}: 'std_err' error bars take no 'value'"
                )));
            }
            ChartErrorBarsType::StandardError
        }
        other => {
            return Err(value_err(format!(
                "{at}: unknown error_bars '{other}' (expected fixed, percent, std_dev or std_err)"
            )))
        }
    };
    let mut out = ChartErrorBars::new();
    out.set_type(kind);
    Ok(out)
}

/// One chart, still unbuilt: the ranges need the row count.
struct Spec {
    kind: ChartType,
    series: Vec<Series>,
    categories: Option<String>,
    row: Option<u32>,
    col: Option<u16>,
    title: Option<String>,
    x_axis: Option<String>,
    y_axis: Option<String>,
    y2_axis: Option<String>,
    width: Option<u32>,
    height: Option<u32>,
    style: Option<u8>,
    legend: Option<bool>,
}

#[derive(Default)]
pub struct Charts(Vec<Spec>);

fn parse_series(value: &Bound<'_, PyAny>, chart: &str) -> PyResult<Vec<Series>> {
    // A str iterates by character, each taken for a column name.
    if value.is_instance_of::<PyString>() {
        return Err(value_err(format!(
            "{chart}: 'series' must be a list of column names or dicts, not a string"
        )));
    }
    // A dict iterates by key, each taken for a column name.
    if value.is_instance_of::<PyDict>() {
        return Err(value_err(format!(
            "{chart}: 'series' must be a list of column names or dicts, not a dict; wrap it \
             in a list"
        )));
    }
    let mut out = Vec::new();
    for item in value.try_iter().map_err(|_| {
        value_err(format!(
            "{chart}: 'series' must be a list of column names or dicts"
        ))
    })? {
        let item = item?;
        // A bare column name is the short form; the dict form is only needed
        // to override the label.
        if let Ok(column) = item.extract::<String>() {
            out.push(Series {
                column,
                ..Series::default()
            });
            continue;
        }
        let map = item.cast::<PyDict>().map_err(|_| {
            value_err(format!(
                "{chart}: each series must be a column name or a dict with 'values'"
            ))
        })?;
        let at = format!("{chart} series {}", out.len());
        reject_unknown_keys(map, &at, &SERIES_KEYS)?;
        let column: String = map
            .get_item("values")?
            .ok_or_else(|| value_err(format!("{chart}: a series dict needs 'values'")))
            .and_then(|v| extract_as(&v, "values", &at))?;
        let color =
            |key: &str, v: Bound<'_, PyAny>| color_at(&extract_as::<String>(&v, key, &at)?, &at);
        out.push(Series {
            column,
            name: opt_at(map, "name", &at)?,
            color: map
                .get_item("color")?
                .map(|v| color("color", v))
                .transpose()?,
            point_colors: match map.get_item("point_colors")? {
                Some(list)
                    if list.is_instance_of::<PyString>() || list.is_instance_of::<PyDict>() =>
                {
                    return Err(value_err(format!(
                        "{at}: 'point_colors' must be a list of colors, not {}",
                        list.get_type().name()?
                    )))
                }
                Some(list) => list
                    .try_iter()
                    .map_err(|_| {
                        value_err(format!("{at}: 'point_colors' must be a list of colors"))
                    })?
                    .map(|c| color("point_colors", c?))
                    .collect::<PyResult<_>>()?,
                None => Vec::new(),
            },
            trendline: map
                .get_item("trendline")?
                .map(|v| trendline(&v, &at))
                .transpose()?,
            error_bars: map
                .get_item("error_bars")?
                .map(|v| error_bars(&v, &at))
                .transpose()?,
            secondary_axis: opt_at(map, "secondary_axis", &at)?.unwrap_or(false),
        });
    }
    if out.is_empty() {
        return Err(value_err(format!(
            "{chart}: 'series' is empty, so the chart would have nothing to draw"
        )));
    }
    Ok(out)
}

fn parse(map: &Bound<'_, PyDict>, chart: &str) -> PyResult<Spec> {
    reject_unknown_keys(map, chart, &KEYS)?;
    let get = |key: &str| map.get_item(key);
    let text = |key: &str| -> PyResult<Option<String>> { opt_at(map, key, chart) };
    let title = |key: &str| -> PyResult<Option<String>> {
        let t = text(key)?;
        if t.as_deref() == Some("") {
            return Err(value_err(format!(
                "{chart}: '{key}' is empty; leave it out for no title"
            )));
        }
        Ok(t)
    };

    let kind = chart_type(
        &get("type")?
            .ok_or_else(|| value_err(format!("{chart}: needs 'type'")))
            .and_then(|v| extract_as::<String>(&v, "type", chart))?,
    )?;
    let series = parse_series(
        &get("series")?.ok_or_else(|| value_err(format!("{chart}: needs 'series'")))?,
        chart,
    )?;

    let categories = text("categories")?;
    // A scatter chart plots x against y, so its categories are the x values
    // rather than labels. The crate rejects a missing one too, but only once
    // every row has been written — this says so before any work is done, and
    // names the key the caller would have to add.
    if categories.is_none() && matches!(kind, ChartType::Scatter | ChartType::ScatterSmooth) {
        return Err(value_err(format!(
            "{chart}: a scatter chart needs 'categories' — they are its \
             x values, not labels"
        )));
    }

    // Excel's schema has no trend line or error bars on these series, so the
    // file would open as damaged.
    if matches!(
        kind,
        ChartType::Pie
            | ChartType::Doughnut
            | ChartType::Radar
            | ChartType::RadarWithMarkers
            | ChartType::RadarFilled
    ) && series
        .iter()
        .any(|s| s.trendline.is_some() || s.error_bars.is_some())
    {
        return Err(value_err(format!(
            "{chart}: a pie, doughnut or radar chart takes no trendline or error_bars"
        )));
    }

    // CT_StockChart holds 3 or 4 series (high-low-close, or open first), and
    // the crate writes each axis as its own stock chart.
    if kind == ChartType::Stock {
        let secondary = series.iter().filter(|s| s.secondary_axis).count();
        let primary = series.len() - secondary;
        if !(3..=4).contains(&primary) || !matches!(secondary, 0 | 3 | 4) {
            return Err(value_err(format!(
                "{chart}: a stock chart takes 3 or 4 series per axis (high, low, close, \
                 or open, high, low, close), not {primary} on the primary axis{}",
                if secondary > 0 {
                    format!(" and {secondary} on the secondary")
                } else {
                    String::new()
                }
            )));
        }
    }

    if matches!(kind, ChartType::Pie | ChartType::Doughnut) {
        for key in ["x_axis", "y_axis", "y2_axis"] {
            if map.contains(key)? {
                return Err(value_err(format!(
                    "{chart}: a pie or doughnut chart has no axes, so '{key}' has nothing to name"
                )));
            }
        }
    }

    if map.contains("y2_axis")? && !series.iter().any(|s| s.secondary_axis) {
        return Err(value_err(format!(
            "{chart}: 'y2_axis' names the secondary axis, but no series has \
             'secondary_axis': True, so there is none"
        )));
    }

    // Wide, so an out-of-range value gets the message below.
    let style: Option<i64> = opt_num_at(map, "style", chart)?;
    if let Some(s) = style {
        if !(1..=48).contains(&s) {
            return Err(value_err(format!(
                "{chart}: 'style' must be 1 to 48, not {s}"
            )));
        }
    }

    // The crate ignores a size of 0 and keeps its default, which would
    // leave the stacking below counting the chart as no rows tall.
    let size = |key: &str| size_opt(map, chart, key, 1);
    let spec = Spec {
        kind,
        series,
        categories,
        row: opt_num_at(map, "row", chart)?,
        col: opt_num_at(map, "col", chart)?,
        title: title("title")?,
        x_axis: title("x_axis")?,
        y_axis: title("y_axis")?,
        y2_axis: title("y2_axis")?,
        width: size("width")?,
        height: size("height")?,
        style: style.map(|s| s as u8),
        legend: opt_at(map, "legend", chart)?,
    };
    // Said before any row is written; a stacked chart is checked again once
    // it has a place.
    spec.check_extent(chart, spec.row.unwrap_or(0), spec.col.unwrap_or(0))?;
    Ok(spec)
}

impl Charts {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Charts(out));
        };
        crate::options::refuse_dict(spec, "charts")?;
        for (index, item) in spec
            .try_iter()
            .map_err(|_| value_err("charts must be a list of dicts".to_string()))?
            .enumerate()
        {
            let item = item?;
            let map = item
                .cast::<PyDict>()
                .map_err(|_| value_err(format!("charts[{index}]: each chart must be a dict")))?;
            out.push(parse(map, &format!("charts[{index}]"))?);
        }
        // The crate keys charts by anchor cell, so a second one there would
        // silently replace the first.
        let mut seen = HashMap::new();
        for (index, spec) in out.iter().enumerate() {
            if let (Some(row), Some(col)) = (spec.row, spec.col) {
                if let Some(first) = seen.insert((row, col), index) {
                    return Err(same_cell("charts", first, index, row, col));
                }
            }
        }
        Ok(Charts(out))
    }

    /// An unknown column warns and the chart is skipped: a chart with a
    /// missing series would draw a misleading picture, which is worse than no
    /// chart, but still not worth failing the export over.
    pub fn apply(
        &self,
        worksheet: &mut Worksheet,
        headers: &[String],
        header_row: u32,
        data_rows: u32,
        py: Python,
    ) -> PyResult<()> {
        if self.0.is_empty() {
            return Ok(());
        }
        let sheet = worksheet.name().to_string();
        let source = Source {
            sheet: &sheet,
            headers,
            header_row,
            data_rows,
        };
        // Next free row per column, for charts not given a row: each lands
        // below the one before rather than on top of it.
        let mut next_row: HashMap<u16, u32> = HashMap::new();
        let mut placed: HashMap<(u32, u16), usize> = HashMap::new();
        // Default placement: one column clear of the data, level with the
        // header, so a chart never lands on top of the table.
        let col_of = |spec: &Spec| spec.col.unwrap_or_else(|| headers.len() as u16 + 1);
        // Counted in default 20 px rows; taller rows only widen the gap.
        let rows_of = |spec: &Spec| spec.height.unwrap_or(288).div_ceil(20);
        // The rows each column's explicitly placed charts take, which a
        // stacked chart steps past.
        let mut taken: HashMap<u16, Vec<(u32, u32)>> = HashMap::new();
        for spec in &self.0 {
            if let Some(row) = spec.row {
                taken
                    .entry(col_of(spec))
                    .or_default()
                    .push((row, row.saturating_add(rows_of(spec))));
            }
        }
        for (index, spec) in self.0.iter().enumerate() {
            let what = format!("charts[{index}] on sheet '{sheet}'");
            let mut known = true;
            for name in spec.columns() {
                known &= crate::options::column_index(headers, name, &what, py)?.is_some();
            }
            // Said even when a column is missing too: with no rows there may
            // be no headers either, and the empty sheet is the real cause.
            if data_rows == 0 {
                crate::errors::warn_py(
                    py,
                    &format!("{what}: the sheet has no data rows, chart skipped"),
                )?;
                continue;
            }
            if !known {
                continue;
            }
            let chart = spec
                .build(&source)
                .map_err(|name| value_err(format!("{what}: unknown column '{name}'")))?;
            let col = col_of(spec);
            let row = match spec.row {
                Some(row) => row,
                None => {
                    let rows = rows_of(spec);
                    let mut row = *next_row.get(&col).unwrap_or(&header_row);
                    while let Some(&(_, end)) = taken.get(&col).and_then(|spans| {
                        spans
                            .iter()
                            .find(|&&(start, end)| start <= row.saturating_add(rows) && row <= end)
                    }) {
                        row = end.saturating_add(1);
                    }
                    next_row.insert(col, row.saturating_add(rows + 1));
                    row
                }
            };
            let at = format!("charts[{index}]");
            if let Err(err) = spec.check_extent(&at, row, col) {
                // A place the caller gave was checked at parse time; one
                // worked out here can run off a very wide or long sheet,
                // which is no reason to lose the whole export.
                if spec.row.is_some() && spec.col.is_some() {
                    return Err(err);
                }
                crate::errors::warn_py(
                    py,
                    &format!(
                        "{at} on sheet '{sheet}': its default place, row {row}, col {col}, \
                         runs past Excel's last row or column, chart skipped; give it \
                         'row' and 'col'"
                    ),
                )?;
                continue;
            }
            if let Some(first) = placed.insert((row, col), index) {
                return Err(same_cell("charts", first, index, row, col));
            }
            worksheet.insert_chart(row, col, &chart).map_err(xlsx_err)?;
        }
        Ok(())
    }
}

/// Two drawings of one kind at one anchor cell: the crate keeps only the last.
pub fn same_cell(what: &str, first: usize, second: usize, row: u32, col: u16) -> PyErr {
    value_err(format!(
        "{what}[{first}] and {what}[{second}] are both at row {row}, col {col}; \
         only one can be anchored to a cell, so the other would be lost"
    ))
}

/// Refuse a drawing anchored, or reaching, past Excel's last row or column:
/// the crate refuses only the anchor cell, as a bare RuntimeError, and writes
/// a far corner out there without complaint. `width` and `height` are in
/// pixels, each with the key, or a phrase, that set it.
// ponytail: counted in default 64 x 20 px cells, so narrowed columns or short
// rows can still overshoot; read the sheet's real sizes if that ever matters.
pub fn check_extent(
    at: &str,
    row: u32,
    col: u16,
    width: (&str, f64),
    height: (&str, f64),
) -> PyResult<()> {
    check_extent_from(at, (row, col), (0.0, 0.0), width, height)
}

/// `check_extent` for a drawing that starts `offset` (x, y) pixels into its
/// anchor cell.
pub fn check_extent_from(
    at: &str,
    (row, col): (u32, u16),
    (x, y): (f64, f64),
    width: (&str, f64),
    height: (&str, f64),
) -> PyResult<()> {
    use crate::errors::LAST_ROW;
    const LAST_COL: u16 = crate::errors::LAST_COL as u16;
    if row > LAST_ROW {
        return Err(value_err(format!(
            "{at}: 'row' must be 0 to {LAST_ROW}, not {row}"
        )));
    }
    if col > LAST_COL {
        return Err(value_err(format!(
            "{at}: 'col' must be 0 to {LAST_COL}, not {col}"
        )));
    }
    for ((key, px), (start, offset, cell, last, what)) in [
        (
            width,
            (f64::from(col), x, 64.0, f64::from(LAST_COL), "column"),
        ),
        (
            height,
            (f64::from(row), y, 20.0, f64::from(LAST_ROW), "row"),
        ),
    ] {
        // The crate ends a drawing that is an exact multiple of the cell size
        // at offset 0 of the next cell, so that cell must exist too.
        if start + ((offset + px) / cell).floor() > last {
            // A key is quoted; a phrase such as "the image's own size" is not.
            let by = if key.contains(' ') {
                key.to_string()
            } else {
                format!("'{key}'")
            };
            return Err(value_err(format!(
                "{at}: {by} makes it {px} px, which reaches past Excel's last {what}"
            )));
        }
    }
    Ok(())
}

/// A drawing's `width` or `height` in pixels. The crate's setters silently
/// keep their default below `floor`, which would also let `check_extent`
/// judge a size the crate never writes, so such a value is refused.
pub fn size_opt(map: &Bound<'_, PyDict>, at: &str, key: &str, floor: u32) -> PyResult<Option<u32>> {
    let v: Option<u32> = opt_num_at(map, key, at)?;
    match v {
        Some(px) if px < floor && floor == 1 => {
            Err(value_err(format!("{at}: '{key}' must be above 0")))
        }
        Some(px) if px < floor => Err(value_err(format!(
            "{at}: '{key}' must be at least {floor}, not {px}"
        ))),
        _ => Ok(v),
    }
}

/// A drawing's size on one axis for `check_extent`: the key when it was
/// given, otherwise the default the crate falls back to.
pub fn sized(key: &'static str, given: Option<u32>, default: u32) -> (&'static str, f64) {
    match given {
        Some(px) => (key, f64::from(px)),
        None if key == "width" => ("its default width", f64::from(default)),
        None => ("its default height", f64::from(default)),
    }
}

/// The sheet a chart reads: its name, headers, and where the data sits.
pub struct Source<'a> {
    pub sheet: &'a str,
    pub headers: &'a [String],
    pub header_row: u32,
    pub data_rows: u32,
}

impl Spec {
    fn check_extent(&self, at: &str, row: u32, col: u16) -> PyResult<()> {
        check_extent(
            at,
            row,
            col,
            sized("width", self.width, 480),
            sized("height", self.height, 288),
        )
    }

    /// Every column the chart reads.
    fn columns(&self) -> impl Iterator<Item = &str> {
        self.series
            .iter()
            .map(|s| s.column.as_str())
            .chain(self.categories.as_deref())
    }

    /// The chart over `source`, or the first column it names that is not
    /// there.
    fn build(&self, source: &Source) -> Result<Chart, String> {
        let find = |name: &String| {
            source
                .headers
                .iter()
                .position(|h| h == name)
                .map(|i| i as u16)
                .ok_or_else(|| name.clone())
        };
        let columns = self
            .series
            .iter()
            .map(|s| Ok((find(&s.column)?, s)))
            .collect::<Result<Vec<_>, String>>()?;
        let category_col = self.categories.as_ref().map(find).transpose()?;
        let (sheet, header_row) = (source.sheet, source.header_row);
        let first = header_row + 1;
        let last = header_row + source.data_rows.max(1);

        let mut chart = Chart::new(self.kind);
        // A line has no fill, so its colour goes on the line itself.
        let lined = matches!(
            self.kind,
            ChartType::Line
                | ChartType::LineStacked
                | ChartType::LinePercentStacked
                | ChartType::Scatter
                | ChartType::ScatterSmooth
                | ChartType::Radar
                | ChartType::RadarWithMarkers
                | ChartType::Stock
        );
        // A scatter's line is hidden and a marked radar has both, so the
        // colour also goes on the markers. A marker given a colour needs a
        // shape, so each takes the one Excel would have picked, in turn.
        let marked = matches!(self.kind, ChartType::Scatter | ChartType::RadarWithMarkers);
        for (i, (col, given)) in columns.into_iter().enumerate() {
            let series = chart.add_series();
            series.set_values((sheet, first, col, last, col));
            if let Some(color) = given.color {
                if marked {
                    const SHAPES: [ChartMarkerType; 6] = [
                        ChartMarkerType::Diamond,
                        ChartMarkerType::Square,
                        ChartMarkerType::Triangle,
                        ChartMarkerType::X,
                        ChartMarkerType::Star,
                        ChartMarkerType::Circle,
                    ];
                    series.set_marker(
                        ChartMarker::new()
                            .set_type(SHAPES[i % SHAPES.len()])
                            .set_format(
                                ChartFormat::new()
                                    .set_solid_fill(ChartSolidFill::new().set_color(color))
                                    .set_line(ChartLine::new().set_color(color)),
                            ),
                    );
                }
                // A format would replace the crate's hidden scatter line.
                if !lined {
                    series.set_format(ChartSolidFill::new().set_color(color));
                } else if self.kind != ChartType::Scatter {
                    series.set_format(ChartLine::new().set_color(color));
                }
            }
            if !given.point_colors.is_empty() {
                series.set_point_colors(&given.point_colors);
            }
            if let Some(t) = &given.trendline {
                series.set_trendline(t);
            }
            // A bar chart's values run along x, and the crate writes only
            // its x error bars.
            if let Some(e) = &given.error_bars {
                if matches!(
                    self.kind,
                    ChartType::Bar | ChartType::BarStacked | ChartType::BarPercentStacked
                ) {
                    series.set_x_error_bars(e);
                } else {
                    series.set_y_error_bars(e);
                }
            }
            if given.secondary_axis {
                series.set_secondary_axis(true);
            }
            match given.name.as_deref() {
                Some(text) => series.set_name(text),
                // Linked to the header cell rather than copied, so the
                // legend follows the header if it is ever edited.
                None => series.set_name((sheet, header_row, col, header_row, col)),
            };
            if let Some(cat) = category_col {
                series.set_categories((sheet, first, cat, last, cat));
            }
        }
        if let Some(title) = &self.title {
            chart.title().set_name(title.as_str());
        }
        if let Some(name) = &self.x_axis {
            chart.x_axis().set_name(name.as_str());
        }
        if let Some(name) = &self.y_axis {
            chart.y_axis().set_name(name.as_str());
        }
        if let Some(name) = &self.y2_axis {
            chart.y2_axis().set_name(name.as_str());
        }
        if let Some(w) = self.width {
            chart.set_width(w);
        }
        if let Some(h) = self.height {
            chart.set_height(h);
        }
        if let Some(style) = self.style {
            chart.set_style(style);
        }
        if self.legend == Some(false) {
            chart.legend().set_hidden();
        }
        Ok(chart)
    }
}

const CHARTSHEET_KEYS: [&str; 2] = ["source", "position"];

/// A sheet that is only a chart, drawn from a data sheet of the same workbook.
pub struct Chartsheet {
    pub name: String,
    /// The data sheet the series read.
    pub source: String,
    /// Where it goes among all the sheets, or `None` for after them.
    pub position: Option<usize>,
    spec: Spec,
}

/// `{name: chart}`, where each chart also names its `source` sheet and may
/// give a `position`. `row`, `col`, `width` and `height` have no meaning on a
/// sheet of its own.
pub fn parse_chartsheets(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Vec<Chartsheet>> {
    let Some(spec) = spec else {
        return Ok(Vec::new());
    };
    let map = spec
        .cast::<PyDict>()
        .map_err(|_| value_err("chartsheets must be a dict keyed by sheet name".into()))?;
    let mut out = Vec::with_capacity(map.len());
    for (key, value) in map.iter() {
        let name = key_str(&key, "chartsheets")?;
        let at = format!("chartsheets['{name}']");
        let chart = value
            .cast::<PyDict>()
            .map_err(|_| value_err(format!("{at}: must be a chart dict")))?
            .copy()?;
        let source: String = chart
            .get_item("source")?
            .ok_or_else(|| value_err(format!("{at}: needs 'source', the data sheet it reads")))
            .and_then(|v| extract_as(&v, "source", &at))?;
        let position: Option<usize> = opt_num_at(&chart, "position", &at)?;
        for (key, does) in [
            ("row", "places"),
            ("col", "places"),
            ("width", "sizes"),
            ("height", "sizes"),
        ] {
            if chart.contains(key)? {
                return Err(value_err(format!(
                    "{at}: '{key}' {does} a chart on a worksheet; a chartsheet is the chart, \
                     filling its tab"
                )));
            }
        }
        let known: Vec<&str> = KEYS
            .iter()
            .filter(|k| !matches!(**k, "row" | "col" | "width" | "height"))
            .chain(&CHARTSHEET_KEYS)
            .copied()
            .collect();
        reject_unknown_keys(&chart, &at, &known)?;
        for key in CHARTSHEET_KEYS {
            chart.del_item(key).ok();
        }
        let spec = parse(&chart, &at)?;
        out.push(Chartsheet {
            name,
            source,
            position,
            spec,
        });
    }
    Ok(out)
}

impl Chartsheet {
    /// The chart, over a source sheet that has been written. A missing
    /// column fails here rather than warning: the sheet would be empty.
    pub fn chart(&self, source: &Source) -> PyResult<Chart> {
        if source.data_rows == 0 {
            return Err(value_err(format!(
                "chartsheets['{}']: sheet '{}' has no data rows to chart",
                self.name, self.source
            )));
        }
        self.spec.build(source).map_err(|column| {
            value_err(format!(
                "chartsheets['{}']: no column '{column}' in sheet '{}'",
                self.name, self.source
            ))
        })
    }
}
