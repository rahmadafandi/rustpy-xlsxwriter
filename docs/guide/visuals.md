# Charts and visuals

```python
from rustpy_xlsxwriter import FastExcel

rows = [
    {"month": "Jan", "sales": 120, "margin": 0.21},
    {"month": "Feb", "sales": 135, "margin": 0.24},
    {"month": "Mar", "sales": 160, "margin": 0.22},
]

chart = {"type": "column", "series": ["sales"], "categories": "month", "title": "Sales"}
FastExcel("chart.xlsx").sheet("Sales", rows, charts=[chart]).save()
```

The examples below reuse `rows` and the imports above.

Series are named by column and cover that column's data rows, so there are no
ranges to compute. The same goes for sparklines and notes; images and
textboxes float above the grid and are placed by row and column.

## Charts

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet(
    rows,
    "charts.xlsx",
    charts=[{
        "type": "column",
        "series": ["sales"],
        "categories": "month",
        "title": "Monthly sales",
        "y_axis": "Units",
    }],
)
```

| Key | Meaning |
|---|---|
| `type` | `area`, `bar`, `column`, `line` (each also `_stacked` and `_percent_stacked`), `pie`, `doughnut`, `radar`, `radar_with_markers`, `radar_filled`, `scatter`, `scatter_smooth`, `stock` |
| `series` | Column names, or [series dicts](#styling-a-series) |
| `categories` | The column for the x axis labels (x values for a scatter chart, where it is required) |
| `title`, `x_axis`, `y_axis`, `y2_axis` | Titles |
| `row`, `col` | Top-left cell, 0-based. Left out, the chart goes one column clear of the data, and each further unplaced chart below the one before |
| `width`, `height` | Pixels, above 0 |
| `style` | 1 to 48 |
| `legend` | `False` hides the legend (shown by default) |

A series name links to the column's header cell, so the legend follows the
header if it is ever edited; pass `{"values": "sales", "name": "Units sold"}`
to set it outright.

![A column chart and a line chart with a trend line and a secondary axis, rendered by LibreOffice](../assets/charts.png)

??? example "Full example: `examples/18_charts.py`"

    ```python
    --8<-- "examples/18_charts.py"
    ```

??? note "Rules"

    - A `stock` chart takes 3 or 4 series: high, low, close, with open first
      for the fourth.
    - Two charts anchored to the same cell raise `ValueError`, since only one
      of them could be kept.
    - A sheet with no data rows gets no chart, with a warning.
    - A scatter chart without `categories` is refused up front rather than
      after the rows are written.
    - An axis title (`x_axis`, `y_axis`, `y2_axis`) on a pie or doughnut
      chart raises, since those have no axes. An empty `title` or axis title
      raises too: leave the key out for no title.

### Styling a series

A series dict takes a colour, a colour per point, a trend line, error bars,
and the secondary axis:

```python
write_worksheet(rows, "styled.xlsx", charts=[{
    "type": "line",
    "categories": "month",
    "y2_axis": "Margin",
    "series": [
        {
            "values": "sales",
            "color": "#1F4E78",
            "trendline": {"type": "linear", "equation": True},  # (1)!
            "error_bars": {"type": "percent", "value": 5},  # (2)!
        },
        {"values": "margin", "secondary_axis": True},  # (3)!
    ],
}])
```

1.  `linear`, `exponential`, `logarithmic`, `power`, `polynomial` (with
    `order`, 2 to 6) or `moving_average` (with `period`, 2 to 255), plus
    `name`, `equation` and `r_squared`. A bare type name such as `"linear"` is
    the short form.
2.  `fixed` (needs `value` above 0), `percent` or `std_dev` (`value` 0 or
    more), or `std_err` (no `value`).
3.  Drawn against the right-hand axis, whose title is `y2_axis`.

- `color` fills a bar, column or pie slice, and colours a line.
- `point_colors` gives each point its own colour, for a pie or one highlighted
  bar.

??? note "What raises"

    - `order` or `period` on a trend line type that does not take it.
    - A trend line or error bars on a pie, doughnut or radar chart.
    - An error bar `value` outside its range.
    - `y2_axis` without a series on the secondary axis, since there is no axis
      to title.

### Chartsheets

A chartsheet is a tab that is only a chart. In `FastExcel` it goes where the
call is, so a chart can open the workbook ahead of its data:

```python
(
    FastExcel("overview.xlsx")
    .chartsheet("Overview", source="Sales",
                chart={"type": "column", "series": ["sales"], "categories": "month"})
    .sheet("Sales", rows)
    .save()
)
```

`chart` takes every key of a `charts` entry except `row`, `col`, `width` and
`height`, since the chart fills its tab; `source` names the data sheet it
reads. `chart` must be a dict (typed `ChartBase`); anything else raises
`TypeError`. `write_worksheets` takes the same as
`chartsheets={"Overview": {"source": "Sales", "position": 0, ...}}`, where a
missing `position` puts the tab after the data sheets. A column the source
lacks, or a source with no data rows, raises `ValueError`, and so does a
workbook of chartsheets alone, from `save()` or the end of a `with` block.

## Sparklines

A one-cell chart per data row. Leave a column empty in the records and point
it at the span it should summarise:

```python
quarters = [
    {"name": "North", "q1": 1, "q2": 5, "q3": 3, "q4": 8, "trend": None},
    {"name": "South", "q1": 4, "q2": 2, "q3": 6, "q4": 5, "trend": None},
    {"name": "East", "q1": 7, "q2": 6, "q3": 8, "q4": 9, "trend": None},
]

write_worksheet(
    quarters,
    "sparklines.xlsx",
    sparklines={"trend": {"from": "q1", "to": "q4", "type": "column", "high_point": True}},
)
```

- Types: `line` (default), `column`, `win_lose`. `from` and `to` must be
  different columns, and the target column must already exist in the data.
- `color`, and `style` (1 to 36); a `color` given with `style` replaces the
  style's line colour.
- Toggles: `high_point`, `low_point`, `first_point`, `last_point`, `markers`,
  `negative_points`, `axis`, `right_to_left`.

## Notes and images

```python
write_worksheet(
    rows,
    "notes.xlsx",
    notes={"sales": "Net of returns and credit notes"},
)
```

A note lands on the column's header cell, where you say what a column means
without widening it. Pass a dict instead of a string for `author`, `width`
and `height` (whole pixels, above 0), `visible` or `background_color`.
An empty note is skipped; one over 32,713 characters, Excel's limit for a
note, raises `ValueError`.

For a note on each data row, name the column that holds the text:

```python
priced = [
    {"item": "a", "price": 10, "why": "list price"},
    {"item": "b", "price": 15, "why": "rush order"},
    {"item": "c", "price": 12, "why": None},
]
write_worksheet(priced, "row-notes.xlsx", note_columns={"price": "why"})
```

Every `price` cell gets the `why` text of its row as a note, and `why` itself
is not written unless `columns` names it. A missing, `None` or empty value
means no note.

An image is placed by `row`/`col`, since it floats above the grid. Give it a
`path`, or raw `data` for a logo already in memory:

```python
write_worksheet(rows, "logo.xlsx", images=[{"path": "logo.png", "row": 0, "col": 5, "scale": 0.5}])
```

Identical images are stored once. `fit_to_cell` sizes the image to its cell
as the sheet finally has it, after row heights, column widths and `autofit`.

??? note "Rules for notes, images, textboxes and buttons"

    - In a DataFrame the note column must be a text column. A note column that
      no record and no DataFrame column holds raises `ValueError`.
    - `scale`, `scale_x` and `scale_y` must be finite and above 0, and a scale
      key alongside `fit_to_cell` raises.
    - `fit_to_cell` on a cell whose row or column is hidden or 0 in size (a 0
      width or height, or a collapsed `outline` group) raises, since there is
      nothing to fit the image to.
    - Two images at the same `row`/`col` raise `ValueError`; so do two
      textboxes, or two buttons.
    - A chart, image, textbox, button or note that starts or reaches past
      Excel's last row or column raises `ValueError`, naming the key or the
      default size that put it there. The far corner is counted in
      default-sized cells (64 x 20 px), and a size that is an exact multiple of
      the cell counts as reaching into the next one, since that is where
      Excel's file ends it. For the same reason a `fit_to_cell` image that
      fills its cell's width on the last column, or its height on the last
      row, is refused.
    - A chart left unplaced whose default place runs off a very wide or long
      sheet is skipped with a warning instead.

## Textboxes

A caption, disclaimer or callout floating above the grid, placed by `row` and
`col` like an image:

```python
write_worksheet(
    rows,
    "textbox.xlsx",
    textboxes=[{
        "text": "Figures for March are provisional",
        "row": 1, "col": 6, "width": 240, "height": 60,
        "fill": "#FFF2CC", "border": "#BF9000", "bold": True, "align": "center",
    }],
)
```

Also takes `font_color`, `font_size` (1 to 4000 points), `italic`, `valign`
(`top`, `middle`, `bottom`), `url` and `alt_text`. `width` and `height` are
pixels, at least 5; the default is 192 x 120. `border` is a colour, or `False`
for none.

Images and textboxes are drawings, not cells, so neither takes the sheet out
of
[constant-memory mode](../performance.md#constant-memory-mode).
