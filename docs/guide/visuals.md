# Charts and visuals

## Charts

Series are named by column and cover that column's data rows, so there are no
ranges to compute:

```python
write_worksheet(
    rows,
    "report.xlsx",
    charts=[{
        "type": "column",
        "series": ["q1", "q2", "q3", "q4"],
        "categories": "region",
        "title": "Quarterly revenue",
        "y_axis": "USD",
    }],
)
```

Types: `area`, `bar`, `column`, `line` (each with `_stacked` and
`_percent_stacked` too), `pie`, `doughnut`, `radar`, `radar_with_markers`,
`radar_filled`, `scatter`, `scatter_smooth`, `stock`. Also takes `row`/`col`,
`title`, `x_axis`, `y_axis`, `y2_axis`, `width`, `height` (pixels, above 0),
`style` (1 to 48) and `legend`. A `stock` chart takes 3 or 4 series: high, low, close, with open
first for the fourth.

A series name links to the column's **header cell**, so the legend follows the
header if it is ever edited; pass `{"values": "q1", "name": "Quarter 1"}` to
set it outright. Left unplaced, a chart lands one column clear of the data
rather than on top of it, and each further unplaced chart goes below the one
before. Two charts anchored to the same cell raise `ValueError`, since only one
of them could be kept. A sheet with no data rows gets no chart, with a warning.

A scatter chart needs `categories` — they are its x values, not labels — and
leaving them out is refused up front rather than after the rows are written.

### Styling a series

A series dict also takes a colour, a colour per point, a trend line, error
bars, and the secondary axis:

```python
charts=[{
    "type": "line",
    "categories": "month",
    "y2_axis": "Margin",
    "series": [
        {"values": "sales", "color": "#1F4E78",
         "trendline": {"type": "linear", "equation": True, "r_squared": True},
         "error_bars": {"type": "percent", "value": 5}},
        {"values": "margin", "secondary_axis": True},
    ],
}]
```

- `color` fills a bar, column or pie slice, and colours a line (a stock
  chart's too).
- `point_colors` gives each point its own colour, for a pie or one highlighted bar.
- `trendline`: `linear`, `exponential`, `logarithmic`, `power`, `polynomial`
  (with `order`, 2 to 5) or `moving_average` (with `period`, 2 to 3), plus
  `name`, `equation` and `r_squared`. A bare type name is the short form. The
  limits are rust_xlsxwriter's, narrower than Excel's. `order` or `period` on
  any other type raises `ValueError`. Pie, doughnut and radar
  charts take no trendline or error bars.
- `error_bars`: `fixed` (needs `value`, above 0), `percent` or `std_dev`
  (`value` 0 or more), or `std_err` (no `value`). A value outside that raises
  `ValueError`.
- `secondary_axis` draws the series against the right-hand axis, whose title
  is `y2_axis`. `y2_axis` without a series on that axis raises `ValueError`,
  since there is no axis to title.

### Chartsheets

A chartsheet is a tab that is only a chart. In `FastExcel` it goes where the
call is, so a chart can open the workbook ahead of its data:

```python
(
    FastExcel("report.xlsx")
    .chartsheet("Overview", source="Sales",
                chart={"type": "column", "series": ["q1", "q2"], "categories": "region"})
    .sheet("Sales", rows)
    .save()
)
```

`chart` takes every key of a `charts` entry except `row`, `col`, `width` and
`height`, which raise `ValueError` since the chart fills its tab, and `source`
names the data sheet it reads. `write_worksheets` takes the same as
`chartsheets={"Overview": {"source": "Sales", "position": 0, ...}}`, where a
missing `position` puts the tab after the data sheets. A column the source
lacks, or a source with no data rows, raises `ValueError`, since the tab would
otherwise be empty.

## Sparklines

A one-cell chart per data row. Leave a column empty in the records and point
it at the span it should summarise:

```python
rows = [{"name": "a", "q1": 1, "q2": 5, "q3": 3, "q4": 8, "trend": None}, ...]

write_worksheet(
    rows,
    "report.xlsx",
    sparklines={"trend": {"from": "q1", "to": "q4", "type": "column",
                          "high_point": True}},
)
```

`from` and `to` must be different columns. Types: `line` (default), `column`,
`win_lose`. Also takes `color`, `style` (1 to
36; a `color` given with it replaces the style's line color) and
the toggles `high_point`, `low_point`, `first_point`, `last_point`, `markers`,
`negative_points`, `axis`, `right_to_left`.

The target column has to be one that already exists — appending one would mean
reaching into the header assembly and column accounting that `formula_columns`
uses, in both row loops, which costs far more than leaving a key out of your
records does.

## Notes and Images

```python
write_worksheet(
    rows,
    "report.xlsx",
    notes={"revenue": "Net of returns and credit notes"},
    images=[{"path": "logo.png", "row": 0, "col": 5, "scale": 0.5}],
)
```

A note lands on the column's **header** cell — where you say what a column
means without widening it or adding a legend sheet. Pass a dict instead of a
string for `author`, `width` and `height` (whole pixels, above 0), `visible` or
`background_color`.

For a note on each data row, name the column that holds the text:

```python
rows = [
    {"item": "a", "price": 10, "why": "list price"},
    {"item": "b", "price": 15, "why": "rush order"},
]
write_worksheet(rows, "report.xlsx", note_columns={"price": "why"})
```

Every `price` cell gets the `why` text of its row as a note, and `why` itself
is not written, unless `columns` names it. A missing, `None` or empty value
means no note. In a DataFrame the note column must be a text column. A note
column that no record and no DataFrame column holds raises `ValueError`.

An image is placed by `row`/`col` rather than by column name, since it floats
above the grid. Give it a `path` or raw `data` — the second is what a web
handler has, a logo already in memory. Identical images are stored once.
Neither costs constant-memory mode. `scale`, `scale_x` and `scale_y` must be
finite and above 0. `fit_to_cell` sizes the image to its cell as the sheet
finally has it, after `row_heights`, `column_width(s)` and `autofit`, so a
scale key alongside it raises `ValueError`. So does `fit_to_cell` on a cell
whose row or column is hidden or 0 in size (a 0 width or height, or a collapsed
`outline` group), since there is nothing to fit the image to. Two images at the same `row`/`col`
raise `ValueError`; so do two textboxes, or two buttons.

A chart, image, textbox, button or note that starts or reaches past Excel's
last row or column raises `ValueError` naming the key, or the default size,
that put it there. The far corner is counted in default-sized cells
(64 × 20 px), and a size that is an exact multiple of the cell counts as
reaching into the next one, since that is where Excel's file ends it. For the
same reason a `fit_to_cell` image that fills its cell's width on the last
column, or its height on the last row, is refused. A chart left unplaced, whose default place runs
off a very wide or long sheet, is skipped with a warning instead.

## Textboxes

A caption, disclaimer or callout floating above the grid, placed by `row` and
`col` like an image:

```python
write_worksheet(
    rows,
    "report.xlsx",
    textboxes=[{
        "text": "Figures for December are provisional",
        "row": 1, "col": 6, "width": 240, "height": 60,
        "fill": "#FFF2CC", "border": "#BF9000", "bold": True, "align": "center",
    }],
)
```

Also takes `width` and `height` (pixels, at least 5: the default is 192 × 120), `font_color`, `font_size` (1 to 4000 points), `italic`, `valign` (`top`, `middle`,
`bottom`), `url` and `alt_text`. `border` is a colour, or `False` for none. A
textbox is a drawing, not a cell, so it keeps constant-memory mode.
