# Tables and conditional formats

```python
from rustpy_xlsxwriter import FastExcel, Format

rows = [
    {"region": "North", "units": 120, "amount": 2400.0},
    {"region": "South", "units": 80, "amount": 1650.5},
    {"region": "East", "units": 150, "amount": 3120.0},
]

red = Format().set_background_color("#FFC7CE")

(
    FastExcel("sales.xlsx")
    .sheet(
        "Sales",
        rows,
        table={"name": "Sales", "style": "medium2"},
        totals_row={"units": "sum", "amount": "sum"},
        totals_label="Total",
        conditional_formats={
            "amount": {"type": "data_bar"},
            "units": {"type": "cell", "criteria": "<", "value": 100, "format": red},
        },
        data_validations={"units": {"type": "whole_number", "criteria": ">=", "value": 0}},
    )
    .save()
)
```

The examples below reuse `rows` and the imports above.

All three features are given per column by header name, and their ranges come
from the rows actually written, so there are no cell bounds to compute.

## Excel tables

`table=True` turns the header and data into an Excel table: filter buttons,
striped rows, and a name formulas can refer to. A dict sets the details:

| Key | Meaning |
|---|---|
| `name` | Table name, for formulas such as `=SUM(Sales[amount])`; unique in the workbook (ignoring case) and not also a defined name, or `ValueError` before anything is written |
| `style` | `"medium2"`, `"Medium 2"` and `"Table Style Medium 2"` are the same; `"none"` drops the styling |
| `banded_rows`, `banded_columns` | Stripes |
| `first_column`, `last_column` | Highlight the first or last column |
| `autofilter` | `False` for a table without filter buttons |

`table=True` uses all of Excel's defaults.

### Totals row

A `totals_row` becomes the table's own totals row. An aggregate there is
written as `SUBTOTAL`, the way Excel writes it, so filtering the table changes
the totals to match the rows left showing. Outside a table the same option
writes a plain `SUM` over every row, or `SUBTOTAL` when the sheet has an
autofilter; see [Totals row](formulas.md#totals-row)
for the aggregates and raw formulas.

??? note "Totals in LibreOffice"

    The totals cells hold the short form Excel itself writes there,
    `SUBTOTAL(109,[amount])`. LibreOffice (checked on 26.2) does not resolve
    that form and shows `#NAME?`. If the file has to calculate there too, name
    the table and give the total as a raw formula with the table name in it,
    which both read:

    ```python
    from rustpy_xlsxwriter import write_worksheet

    write_worksheet(
        rows,
        "sales.xlsx",
        table={"name": "Sales"},
        totals_row={"amount": "=SUBTOTAL(109,Sales[amount])"},
    )
    ```

!!! info "Tables and other options"

    - A table has its own filter buttons, so `autofilter=True` beside it
      raises rather than writing two filters over the same cells. Pass
      `table={"autofilter": False}` for a table without buttons.
    - A table takes the sheet out of
      [constant-memory mode](../performance.md#constant-memory-mode): Excel
      stores the header and totals cells as part of the table, and their size
      is only known once every row is written.

??? example "Full example: `examples/17_tables.py`"

    ```python
    --8<-- "examples/17_tables.py"
    ```

## Conditional formatting

Rules cover the column's data rows, never the header:

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet(
    rows,
    "report.xlsx",
    conditional_formats={
        "amount": {"type": "data_bar", "color": "#638EC6"},
        "units": {"type": "3_color_scale"},
        "region": {"type": "text", "criteria": "contains", "value": "th",
                   "format": Format().set_bold()},
    },
)
```

Pass a list to stack several rules on one column:

```python
gold = Format().set_background_color("#FFD966")
write_worksheet(rows, "report.xlsx", conditional_formats={
    "amount": [{"type": "data_bar"}, {"type": "top", "value": 1, "format": gold}],
})
```

| Type | Highlights |
|---|---|
| `cell` | Values matching `criteria` (`>`, `<`, `between`, ...) and `value` |
| `data_bar` | A bar in each cell, sized by value |
| `2_color_scale`, `3_color_scale` | A fill graded by value |
| `icon_set` | An icon per cell, by value |
| `text` | Text that `contains`, `begins_with`, ... a value |
| `top` | The top (or bottom) N values |
| `average` | Values above or below the average |
| `duplicate`, `unique` | Repeated or one-off values |
| `blank`, `no_blanks` | Empty or non-empty cells |
| `error`, `no_errors` | Cells holding an error value |
| `formula` | Rows where a formula is true |
| `date` | Dates relative to today |

![Data bars, a colour scale and highlight rules, rendered by LibreOffice](../assets/conditional-formats.png)

??? example "Full example: `examples/19_conditional_formats.py`"

    ```python
    --8<-- "examples/19_conditional_formats.py"
    ```

### Icon sets

```python
write_worksheet(rows, "icons.xlsx", conditional_formats={
    "units": {"type": "icon_set", "icons": "3_traffic_lights"},
    "amount": {"type": "icon_set", "icons": "3_arrows",
               "thresholds": [2000, 3000], "threshold_type": "number"},
})
```

`icons` names the set the way Excel's menu does: `3_arrows`, `3_flags`,
`3_traffic_lights`, `3_stars`, `4_arrows`, `4_red_to_black`, `5_arrows`,
`5_quadrants` and the rest, with or without underscores.

- Without `thresholds` the icons split the range into equal percent bands.
- `thresholds` gives the value where each icon after the first begins, so a
  three-icon set takes two. Above, an amount under 2000 gets the down arrow,
  2000 to 3000 the sideways one, and 3000 or more the up arrow.
- `threshold_type` is `percent` (the default), `number`, `percentile` or
  `formula`. A `formula` threshold takes `{row}` and `{first}`, as a
  [`formula` rule](#blanks-errors-formulas-and-dates) does.
- `reverse` flips the icon order, and `icons_only` hides the numbers.

### Blanks, errors, formulas and dates

```python
write_worksheet(rows, "rules.xlsx", conditional_formats={
    "region": {"type": "blank", "format": red},
    "amount": {"type": "error", "format": red},
    "units": {"type": "formula", "value": "=$C{row}>3000", "format": red},
})
```

A `formula` rule is written for the column's first data cell and Excel shifts
it down the rows, so `$C{row}` means "column C on this row" for every row.
`{row}` (or `{first}`, the same row) becomes the first data row, so the
formula stays right whatever `header_row` is; a literal `$C2` works too.

A `date` rule's `criteria` is `yesterday`, `today`, `tomorrow`,
`last_7_days`, `last_week`, `this_week`, `next_week`, `last_month`,
`this_month` or `next_month`, measured from the day the file is opened.

### Data bar styling

A `data_bar` takes:

- `color`, `border_color`, `negative_color`, `negative_border_color`,
  `axis_color`;
- `axis_position`: `automatic`, `midpoint` or `none`;
- `direction`: `context`, `left_to_right` or `right_to_left`;
- `solid` for a flat fill instead of a gradient, `border=False`, `bar_only`
  to hide the number, and `classic` for the Excel 2007 look.

??? note "What raises and what warns"

    - An unknown column warns and is skipped: a rule that cannot be placed
      costs shading, not the export. The warning names the sheet:
      `conditional_formats on sheet 'S': unknown column 'x', skipped`.
    - An unknown type or criteria raises, since that is a mistake in the code
      rather than in the data.
    - A key the rule's type does not use raises: a `format` on a data bar, a
      `min` on a colour scale, `threshold_type` without `thresholds`, a `min`
      or `max` on a `cell` rule whose criteria is not `between` or
      `not_between`, or a `value` on one that is.
    - A `between` or `not_between` rule whose `min` is above its `max`
      raises, as in data validation.
    - A NaN or infinite value, or a bool where a number goes, raises.

## Data validation

Validation limits what a user can type into a column, and adds a dropdown for
a `list`:

```python
write_worksheet(
    rows,
    "entry.xlsx",
    data_validations={
        "region": {"type": "list", "values": ["North", "South", "East", "West"],
                   "input_message": "Pick one"},
        "units": {"type": "whole_number", "criteria": ">=", "value": 0,
                  "error_message": "Units cannot be negative"},
        "amount": {"type": "decimal", "criteria": "between", "min": 0, "max": 10000},
    },
)
```

Types: `list` (the dropdown), `whole_number`, `decimal`, `text_length`,
`custom` and `any`. Criteria are `==`, `!=`, `>`, `>=`, `<`, `<=`,
`between` and `not_between`, or the word forms `equal_to`,
`greater_than_or_equal_to` and so on; conditional format `cell` rules take
the same. Rules cover the column's data rows, never the header.

A `custom` rule takes a `formula`, written for the first data cell like a
conditional format `formula` rule, with `{row}` or `{first}` for that row:

```python
write_worksheet(rows, "entry.xlsx", data_validations={
    "units": {"type": "custom", "formula": "=MOD(B{row},10)=0",
              "error_message": "Units come in tens"},
})
```

Every type except `any` also takes `input_title`, `input_message`,
`error_title`, `error_message`, `error_style` (`stop`, `warning`,
`information`) and `ignore_blank`; `show_dropdown` is for `list` only, and
`any` takes just `input_title` and `input_message`. A key the type does not
use raises `ValueError`, naming the keys it does take.

??? note "What raises"

    Values Excel would refuse, or that would be written wrong, raise
    `ValueError` instead of producing a file Excel will not open:

    - an inline `list` longer than 255 characters, separators included;
    - an `input_title` or `error_title` over 32 characters, or an
      `input_message` or `error_message` over 255;
    - an empty `list`, or a `list` value with a comma, which Excel would split
      into two items;
    - a fraction for `whole_number` or `text_length`;
    - a value outside a 32-bit integer for `whole_number`, or negative for
      `text_length`;
    - NaN, infinity, or a bool where a number goes;
    - a `min` above `max`, since no entry would pass;
    - a `min` or `max` without `between` or `not_between`, or a `value` with
      them.

??? example "Full example: `examples/20_data_validation.py`"

    ```python
    --8<-- "examples/20_data_validation.py"
    ```
