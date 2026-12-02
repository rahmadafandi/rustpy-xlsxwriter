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

use pyo3::prelude::*;
use pyo3::types::{PyAnyMethods, PyDict};
use rust_xlsxwriter::{
    Chart, ChartErrorBars, ChartErrorBarsType, ChartFormat, ChartLine, ChartMarker,
    ChartMarkerType, ChartSolidFill, ChartTrendline, ChartTrendlineType, ChartType, Color,
    Worksheet,
};

use crate::format::parse_color;
use crate::options::{opt, reject_unknown_keys, value_err};
use crate::worksheet::xlsx_err;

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
            .ok_or_else(|| value_err(format!("{at}: a trendline dict needs 'type'")))?
            .extract()?,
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
    // rust_xlsxwriter 0.105 refuses an order past 5 and a period past 3,
    // narrower than Excel, and only once the chart is inserted. Said here,
    // with the limits it actually holds.
    let number = |key: &str, max: u8| -> PyResult<u8> {
        let n = match get(key)? {
            Some(v) => v.extract()?,
            None => 2,
        };
        if !(2..=max).contains(&n) {
            return Err(value_err(format!(
                "{at}: trendline '{key}' must be 2 to {max}, not {n}"
            )));
        }
        Ok(n)
    };
    let trend = match kind.as_str() {
        "linear" => ChartTrendlineType::Linear,
        "exponential" => ChartTrendlineType::Exponential,
        "logarithmic" => ChartTrendlineType::Logarithmic,
        "power" => ChartTrendlineType::Power,
        "polynomial" => ChartTrendlineType::Polynomial(number("order", 5)?),
        "moving_average" => ChartTrendlineType::MovingAverage(number("period", 3)?),
        other => {
            return Err(value_err(format!(
                "{at}: unknown trendline '{other}' (expected linear, exponential, \
                 logarithmic, power, polynomial or moving_average)"
            )))
        }
    };
    let mut out = ChartTrendline::new();
    out.set_type(trend);
    if let Some(v) = get("name")? {
        out.set_name(v.extract::<String>()?);
    }
    if let Some(v) = get("equation")? {
        out.display_equation(v.extract()?);
    }
    if let Some(v) = get("r_squared")? {
        out.display_r_squared(v.extract()?);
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
                .ok_or_else(|| value_err(format!("{at}: an error_bars dict needs 'type'")))?
                .extract()?,
            opt(m, "value")?,
        ),
        None => (
            value.extract().map_err(|_| {
                value_err(format!("{at}: 'error_bars' must be a type name or a dict"))
            })?,
            None,
        ),
    };
    let sized = |default: f64| size.unwrap_or(default);
    let kind = match kind.as_str() {
        "fixed" => ChartErrorBarsType::FixedValue(
            size.ok_or_else(|| value_err(format!("{at}: 'fixed' error bars need a 'value'")))?,
        ),
        "percent" => ChartErrorBarsType::Percentage(sized(5.0)),
        "std_dev" => ChartErrorBarsType::StandardDeviation(sized(1.0)),
        "std_err" => ChartErrorBarsType::StandardError,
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
            .ok_or_else(|| value_err(format!("{chart}: a series dict needs 'values'")))?
            .extract()?;
        let color = |v: Bound<'_, PyAny>| parse_color(&v.extract::<String>()?);
        out.push(Series {
            column,
            name: opt(map, "name")?,
            color: map.get_item("color")?.map(color).transpose()?,
            point_colors: match map.get_item("point_colors")? {
                Some(list) => list
                    .try_iter()?
                    .map(|c| color(c?))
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
            secondary_axis: opt(map, "secondary_axis")?.unwrap_or(false),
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
    let text = |key: &str| -> PyResult<Option<String>> {
        match map.get_item(key)? {
            Some(v) => Ok(Some(v.extract()?)),
            None => Ok(None),
        }
    };

    let kind = chart_type(
        &get("type")?
            .ok_or_else(|| value_err(format!("{chart}: needs 'type'")))?
            .extract::<String>()?,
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

    Ok(Spec {
        kind,
        series,
        categories,
        row: opt(map, "row")?,
        col: opt(map, "col")?,
        title: text("title")?,
        x_axis: text("x_axis")?,
        y_axis: text("y_axis")?,
        y2_axis: text("y2_axis")?,
        width: opt(map, "width")?,
        height: opt(map, "height")?,
        style: opt(map, "style")?,
        legend: opt(map, "legend")?,
    })
}

impl Charts {
    pub fn from_py(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Self> {
        let mut out = Vec::new();
        let Some(spec) = spec else {
            return Ok(Charts(out));
        };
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
        if self.0.is_empty() || data_rows == 0 {
            return Ok(());
        }
        let warnings = py.import("warnings")?;
        let sheet = worksheet.name().to_string();
        let source = Source {
            sheet: &sheet,
            headers,
            header_row,
            data_rows,
        };
        for (index, spec) in self.0.iter().enumerate() {
            let chart = match spec.build(&source) {
                Ok(chart) => chart,
                Err(name) => {
                    warnings.call_method1(
                        "warn",
                        (format!(
                            "charts[{index}]: unknown column '{name}', chart skipped"
                        ),),
                    )?;
                    continue;
                }
            };
            // Default placement: one column clear of the data, level with the
            // header, so a chart never lands on top of the table.
            let row = spec.row.unwrap_or(header_row);
            let col = spec.col.unwrap_or_else(|| headers.len() as u16 + 1);
            worksheet.insert_chart(row, col, &chart).map_err(xlsx_err)?;
        }
        Ok(())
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
/// give a `position`. `row` and `col` have no meaning on a sheet of its own.
pub fn parse_chartsheets(spec: Option<&Bound<'_, PyAny>>) -> PyResult<Vec<Chartsheet>> {
    let Some(spec) = spec else {
        return Ok(Vec::new());
    };
    let map = spec
        .cast::<PyDict>()
        .map_err(|_| value_err("chartsheets must be a dict keyed by sheet name".into()))?;
    let mut out = Vec::with_capacity(map.len());
    for (key, value) in map.iter() {
        let name: String = key.extract()?;
        let at = format!("chartsheets['{name}']");
        let chart = value
            .cast::<PyDict>()
            .map_err(|_| value_err(format!("{at}: must be a chart dict")))?
            .copy()?;
        let source: String = chart
            .get_item("source")?
            .ok_or_else(|| value_err(format!("{at}: needs 'source', the data sheet it reads")))?
            .extract()?;
        let position: Option<usize> = opt(&chart, "position")?;
        for key in CHARTSHEET_KEYS {
            chart.del_item(key).ok();
        }
        for key in ["row", "col"] {
            if chart.contains(key)? {
                return Err(value_err(format!(
                    "{at}: '{key}' places a chart on a worksheet; a chartsheet is the chart"
                )));
            }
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
        self.spec.build(source).map_err(|column| {
            value_err(format!(
                "chartsheets['{}']: no column '{column}' in sheet '{}'",
                self.name, self.source
            ))
        })
    }
}
