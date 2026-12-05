# Formatting

## Cell formatting

Build a reusable `Format` and attach it per column or to the header row:

```python
from rustpy_xlsxwriter import FastExcel, Format

money = Format().set_num_format("$#,##0.00").set_font_color("#006600")
header = Format().set_bold().set_background_color("#1F4E78").set_font_color("white")

(
    FastExcel("out.xlsx")
    .sheet("Products", rows, header_format=header, column_formats={"price": money})
    .save()
)
```

`Format` chains setters (font, fill, border, alignment, number format). Colors
accept `"#RRGGBB"` or names (`"red"`); enum-valued setters take lowercase strings
(`set_align("center")`, `set_border("thin")`). A column's format wins over
`float_format` / `datetime_format`. For `write_worksheets`, pass `column_formats` /
`header_format` as dicts keyed by sheet name (with a `"general"` fallback key).
A key that names no sheet warns and is ignored; keys match the sheet name
exactly, case included.

> **Note:** a column format wins *entirely* over the automatic number format. On
> a date/datetime column, a `Format` without `set_num_format(...)` makes cells
> show the raw Excel serial number — chain `.set_num_format("yyyy-mm-dd")` (or
> similar) to keep a date display.

### Rich text

`RichText` puts more than one style in one cell. It is a value, so it goes
wherever a value does: in records, in a DataFrame object column, or in
`cells`:

```python
from rustpy_xlsxwriter import Format, RichText

bold = Format().set_bold()
rows = [{"summary": RichText(("Total: ", bold), "5 items")}]
write_worksheet(rows, "report.xlsx")
```

Each segment is plain text or a `(text, Format)` pair. A column format or the
band fill still applies to the cell as a whole. CSV has no styles and writes
the plain text, `Total: 5 items`.

## Column widths

Columns use Excel's default width unless you ask for something else. Pass
`autofit=True` to size them to their contents, or set widths yourself (Excel
character units):

```python
from rustpy_xlsxwriter import FastExcel

(
    FastExcel("out.xlsx")
    .sheet("RawData", rows, column_width=15)                    # uniform
    .sheet("Meta", meta, column_widths={"row": 7, "var": 22})   # per-column (by name)
    .sheet("Other", rows, column_widths=[7, 22, 40])            # per-column (positional)
    .save()
)
```

`column_widths` overrides `column_width` per named/positional column, and explicit
widths win over `autofit=True`. Unknown column names and out-of-range list indices
emit a warning and are skipped. A width above 255, Excel's maximum, is written
as 255. For `write_worksheets`, pass `column_width` /
`column_widths` as dicts keyed by sheet name (with a `"general"` fallback key).

## Freeze Panes

```python
# Freeze header row on all sheets
FastExcel("frozen.xlsx").freeze(row=1).sheet("Sheet1", data).save()

# Per-sheet freeze configuration
(
    FastExcel("custom.xlsx")
    .freeze(row=1)                             # all sheets
    .freeze(row=1, col=2, sheet="Details")     # override for Details
    .sheet("Summary", summary_data)
    .sheet("Details", detail_data)
    .save()
)
```

Calls merge field by field: `.freeze(row=1).freeze(col=1)` freezes both, and
a sheet's own `row` or `col` overrides the workbook-wide one while inheriting
the field it leaves out.

## Row Layout: Merged Headers, Borders, Banding

Crosstab and summary reports need structure above and across the data rows.
Everything here is declared up front, per sheet:

```python
from rustpy_xlsxwriter import FastExcel, Format

banner = Format().set_bold().set_align("center").set_background_color("#1F4E78")
under_header = Format().set_border_bottom("thin")

(
    FastExcel("crosstab.xlsx")
    .sheet(
        "Survey",
        rows,
        header_row=1,                                    # leave row 0 for banners
        merge_ranges=[(0, 1, 0, 2, "Gender", banner)],   # "Gender" spans B:C
        row_heights={0: 28, 1: 22},
        row_formats={1: under_header},                   # rule under the header
        banded_rows="#F2F2F2",                           # alternating fill
    )
    .save()
)
```

| Option | Effect |
|---|---|
| `header_row` | 0-based row for headers; data starts on the next row |
| `merge_ranges` | `(first_row, first_col, last_row, last_col, value[, format])`; `value` takes what a `cells` value does, `None` for blank |
| `row_heights` | `{row_index: height}` in points, 0 to 409 |
| `row_formats` | `{row_index: Format}` — borders under headers, above totals; a cell's own format (bold headers, a band, a number format) gets it merged in |
| `banded_rows` | Background colour for every other data row |
| `autofilter` | Filter dropdowns over the header row and its data, and optionally the filter itself |
| `cells` | Single cells outside the data, keyed by A1 reference |
| `url_columns` | Column names whose text cells become clickable links |
| `totals_row` | Aggregate formulas in a row below the data |
| `formula_columns` | Computed columns appended after the data |

### Single cells

A title, a date stamp or a signature line goes in `cells`, keyed by A1
reference:

```python
write_worksheet(
    rows,
    "report.xlsx",
    header_row=2,
    cells={
        "A1": {"value": "Sales report", "format": Format().set_bold()},
        "A2": datetime.date.today(),
        "F1": {"formula": "=SUM(B4:B100)", "note": "all regions"},
    },
)
```

A value is text, `RichText`, a number, a bool, a date or `None`. Text is never
read as a formula, so a formula goes under `formula`. The dict form also takes `format`
and `note`. Cells on or above the header row keep constant-memory mode. A cell
below it, beside or under the data, is written after the data, and the sheet
is buffered to make that possible. A cell on the header or the data itself,
totals row included, raises `ValueError`, since one would overwrite the other;
beside or below them is fine. So does a cell inside a merged range, which the
merge would hide; give the merge that value instead.

`autofilter=True` sizes its own range from the rows actually written, so it
follows `header_row` and needs no manual bounds:

```python
FastExcel("report.xlsx").freeze(row=1).sheet("Data", rows, autofilter=True).save()
```

### Filtering rows

A dict instead of `True` sets the filter too, by column name:

```python
write_worksheet(
    rows,
    "report.xlsx",
    autofilter={
        "region": ["North", "South"],                     # one of these values
        "amount": {"criteria": ">", "value": 1000},       # a condition
        "note":   {"criteria": "contains", "value": "late",
                   "or": {"criteria": "contains", "value": "lost"}},
    },
)
```

A list keeps the rows holding one of its values, matched the way Excel matches
them: ignoring case and surrounding spaces, and `None` (or NaN, `pd.NA`,
`pd.NaT`) in the list keeps blank cells, and the `na_rep` text too when one is set, since missing values hold it. A condition dict takes `criteria` (`==`, `!=`, `>`, `>=`, `<`, `<=`,
`begins_with`, `does_not_begin_with`, `ends_with`, `does_not_end_with`,
`contains`, `does_not_contain`) and `value`, and Excel allows one more
condition per column, under `and` or `or`. Filters on several columns all
apply. Only strings and numbers can be filter values. An infinity, in a list
or a condition, matches the cells holding the `inf_value` text (`-inf` its `-`
form), as NaN in a list keeps the `na_rep` text; with no `inf_value` an
infinity is written blank, so it raises and `None` in a list picks it. A
blank `inf_value` is written as no cell too, so an infinity in a list then
picks blanks, and in a condition it raises. On a column holding numbers, an `na_rep` or `inf_value` that reads as a number
(`"0"`) raises when the filter substitutes it, as an explicit `"0"` does: it
cannot match the number. An integer past 2^53, written as text, is matched as that text.

Excel does not run a saved filter when it opens the file; it shows whatever
rows the file left visible. So the rows that do not match are written hidden,
and clearing the filter in Excel brings them back.

> **Filter conditions turn off constant-memory mode for that sheet**, like a
> table. Deciding which rows to hide needs every row's values,
> and in constant-memory mode they are gone by the time the filter is applied.
> `autofilter=True` on its own has no such cost.

A condition on a `formula_columns` column raises: its value is not known until
Excel calculates it, so every row would be written hidden. So does a condition
on a column holding dates, times or booleans: the rows are hidden by comparing
each cell with the filter value, and a date or bool cell cannot be compared.
Picking only blanks (`[None]`) or non-blanks (`{"criteria": "!=", "value": " "}`,
Excel's own form) works on them, and `autofilter=True` over such a sheet
is fine.

A number cell is only ever matched against a number, so on a column holding
numbers a text condition raises too: non-blanks, `!=`, `<`, `contains` and the
rest with a text value would hide every number row, and so would `contains`,
`begins_with`, `ends_with` and their `does_not_` forms with any value, a number
included. A column counts as holding numbers only once a number cell is
written to it: one holding only missing values, NaN, infinities or integers
past 2^53 holds text, and takes text conditions. Equal to a text value, or
a list of text values, is allowed, since a number never equals it; one that
reads as a number, such as `"1"`, raises, as Excel would match it against the
number 1. Pass the number itself. Blanks (`[None]`) work on any column.

Excel shows a blank cell under a negative condition: `!=`, and the
`does_not_` forms. The rows hidden when the file is written never match a
blank against a condition, so such a condition on a column with blank cells
(a missing value with no `na_rep`, a missing key, an empty string) raises
rather than open with those rows hidden. Give the blanks a value with
`na_rep`, or list the values to show.

A condition value with `*`, `?` or `~` raises too: Excel reads them as
wildcards, where the hidden rows are worked out matching them literally. Use
`begins_with`, `ends_with` or `contains`, or a list of exact values. So does a
blank or space-padded text value, other than `" "` in non-blanks, since the
hidden rows are worked out with the spaces trimmed.

## Excel tables

`table=True` turns the header and data into an Excel table: filter buttons,
striped rows, and a name formulas can refer to.

```python
write_worksheet(
    rows,
    "sales.xlsx",
    table={"name": "Sales", "style": "medium2"},
    totals_row={"amount": "sum", "units": "average"},
    totals_label="Total",
)
```

The dict takes `name`, `style`, `banded_rows`, `banded_columns`,
`first_column`, `last_column` and `autofilter`; `table=True` is all of Excel's
defaults. `style` is forgiving about spelling: `"medium2"`, `"Medium 2"` and
`"Table Style Medium 2"` are the same style, and `"none"` drops the styling.

A `totals_row` becomes the table's own totals row. An aggregate there is
written as `SUBTOTAL`, the way Excel writes it, so filtering the table changes
the totals to match the rows left showing. Outside a table the same option
writes a plain `SUM` over every row. `product` and raw formulas carry over as
custom totals.

The totals cells hold the short form Excel itself writes there,
`SUBTOTAL(109,[amount])`. LibreOffice (checked on 26.2) does not resolve that
form and shows `#NAME?`. If the file has to calculate there too, name the table
and give the total as a raw formula with the table name in it, which both
read: `table={"name": "Sales"}, totals_row={"amount": "=SUBTOTAL(109,Sales[amount])"}`.

A table has its own filter buttons, so `autofilter=True` beside it raises
rather than writing two filters over the same cells, which Excel repairs on
open. Pass `table={"autofilter": False}` for a table without buttons.

> **A table turns off constant-memory mode for that sheet**, the same trade-off
> as `dedupe_strings` and filter conditions. Excel stores a table's header and totals
> cells as part of it, and in constant-memory mode those rows have already been
> written by the time the table's size is known.

## Conditional Formatting

Rules are given per column and cover that column's data rows — never the
header — with the range taken from the rows actually written, so there are no
bounds to compute:

```python
write_worksheet(
    rows,
    "report.xlsx",
    conditional_formats={
        "revenue": {"type": "data_bar", "color": "#638EC6"},
        "margin":  {"type": "3_color_scale"},
        "overdue": {"type": "cell", "criteria": ">", "value": 30,
                    "format": Format().set_background_color("#FFC7CE")},
        "status":  {"type": "text", "criteria": "contains", "value": "FAIL",
                    "format": Format().set_bold()},
    },
)
```

Types: `cell`, `data_bar`, `2_color_scale`, `3_color_scale`, `icon_set`,
`text`, `top`, `average`, `duplicate`, `unique`, `blank`, `no_blanks`, `error`,
`no_errors`, `formula` and `date`. Pass a list to stack several on one column:

```python
conditional_formats={"score": [{"type": "data_bar"},
                               {"type": "top", "value": 3, "format": gold}]}
```

### Icon sets

```python
conditional_formats={
    "score": {"type": "icon_set", "icons": "3_traffic_lights"},
    "growth": {"type": "icon_set", "icons": "3_arrows",
               "thresholds": [0, 10], "threshold_type": "number"},
}
```

`icons` names the set the way Excel's menu does: `3_arrows`, `3_flags`,
`3_traffic_lights`, `3_stars`, `4_arrows`, `4_red_to_black`, `5_arrows`,
`5_quadrants` and the rest, spelled with or without underscores. Without
`thresholds` the icons split the range into equal percent bands, as Excel does.
`thresholds` gives the value where each icon after the first begins, so a
three-icon set takes two; above, growth under 0 gets the down arrow, 0 to 10 the
sideways one, and 10 or more the up arrow. `threshold_type` is `percent` (the
default), `number`, `percentile` or `formula`. `reverse` flips the icon order,
and `icons_only` hides the numbers.

### Blanks, errors, formulas and dates

```python
conditional_formats={
    "email":   {"type": "blank", "format": red},
    "ratio":   {"type": "error", "format": grey},
    "name":    {"type": "formula", "value": "=$C2<0", "format": red},
    "due":     {"type": "date", "criteria": "last_7_days", "format": bold},
}
```

A `formula` rule is written for the column's first data cell and Excel shifts
it down the rows, so `$C2` means "column C on this row" for every row. A
`date` rule's criteria are `yesterday`, `today`, `tomorrow`, `last_7_days`,
`last_week`, `this_week`, `next_week`, `last_month`, `this_month` and
`next_month`, measured from the day the file is opened.

### Data bar styling

A `data_bar` takes `color`, `border_color`, `negative_color`,
`negative_border_color`, `axis_color`, `axis_position` (`automatic`,
`midpoint`, `none`), `direction` (`context`, `left_to_right`,
`right_to_left`), `solid` for a flat fill instead of a gradient, `border=False`,
`bar_only` to hide the number, and `classic` for the Excel 2007 look.

An unknown column warns and is skipped — a rule that cannot be placed costs
shading, not the export. An unknown type or criteria raises, since that is a
mistake in the code rather than in the data. So does a key the rule's type
does not use — a `format` on a data bar, a `min` on a colour scale,
`threshold_type` without `thresholds`, a `min` or `max` on a `cell` rule whose
criteria is not `between` or `not_between`, or a `value` on one that is — and
a NaN or infinite value, or a bool where a number goes.
