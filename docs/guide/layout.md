# Printing and sheet setup

```python
from rustpy_xlsxwriter import FastExcel

rows = [
    {"sku": "00123", "q1": 10, "q2": 12, "q3": 9},
    {"sku": "00456", "q1": 7, "q2": 8, "q3": 11},
    {"sku": "00789", "q1": 3, "q2": 5, "q3": 4},
]

(
    FastExcel("printable.xlsx", properties={"title": "Q3 stock"})
    .sheet(
        "Stock",
        rows,
        page_setup={"landscape": True, "repeat_rows": 0},
        sheet_view={"tab_color": "#C00000", "zoom": 120},
    )
    .save()
)
```

The examples below reuse `rows` and the imports above.

This page covers what surrounds the data: paper, the screen, grouping,
protection, file properties and macros.

## Printing

Excel has about twenty page-setup settings, so they arrive as one mapping
rather than twenty keywords:

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet(
    rows,
    "print.xlsx",
    page_setup={
        "landscape": True,
        "fit_to_pages": (1, 0),  # (1)!
        "repeat_rows": 0,  # (2)!
        "margins": {"left": 0.5},  # (3)!
        "footer": "&RPage &P of &N",  # (4)!
    },
)
```

1.  `(wide, tall)`: one page wide, as many tall as needed. Cannot be combined
    with `scale`. A list works too, here and in `print_area`.
2.  The header row on every printed page. Takes a row index or a
    `(first, last)` pair (tuple or list); `repeat_columns` works the same way.
3.  In inches. Sides left out keep Excel's defaults.
4.  Excel's header and footer codes: `&R` right section, `&P` page number,
    `&N` page count.

All keys: `landscape`, `paper_size`, `margins`, `print_area`, `repeat_rows`,
`repeat_columns`, `fit_to_pages`, `scale`, `center_horizontally`,
`center_vertically`, `print_gridlines`, `print_headings`,
`first_page_number`, `header`, `footer`.

??? note "What raises"

    An unknown key raises, and so does `scale` together with `fit_to_pages`.
    Values Excel would refuse raise `ValueError` rather than being dropped:
    `scale` outside 10 to 400, a `header` or `footer` over 255 characters, a
    negative margin, an inverted `print_area` or repeat range, and a
    `first_page_number` of 0. A picture code (`&G` or `&[Picture]`) in
    `header` or `footer` raises too, since there is no option to supply the
    image.

### A complete report

A title above the data, rich text, banding and page setup together:

```python
--8<-- "examples/22_report_layout.py"
```

![A printed report page with a title, a dark header row, banded rows and a page footer, rendered by LibreOffice](../assets/report-layout.png)

## Outline grouping

The collapsible `+`/`-` brackets in Excel's margin:

```python
write_worksheet(
    rows,
    "outline.xlsx",
    outline={
        "columns": [{"from": "q1", "to": "q3", "collapsed": True}],
        "rows": [{"from": 1, "to": 3}],
    },
)
```

Rows are given by 0-based sheet index, like `row_heights`; columns by header
name, like everything else keyed by column. `symbols_above` and
`symbols_to_left` choose which side the summary sits on. Groups keep the sheet
in [constant-memory mode](../performance.md#constant-memory-mode).

## Sheet view and error indicators

```python
write_worksheet(
    rows,
    "view.xlsx",
    sheet_view={"tab_color": "#C00000", "gridlines": False, "zoom": 120},
    ignore_errors=["sku"],
)
```

`sheet_view` covers the screen, and is kept apart from `page_setup`, which
covers paper:

- `tab_color`, `gridlines`, `zoom` (10 to 400), `right_to_left`, `hidden`,
  `selected`.
- Hiding the first sheet makes the first visible one active; hiding every
  sheet raises, since Excel needs one to show.

`ignore_errors` removes Excel's green triangles. A list of column names means
`number_stored_as_text`, which is the usual reason: an ID, SKU or postcode
column is digits stored as text on purpose, and Excel flags every cell. Pass a
dict to name another error, one per column, since Excel allows a single
ignore rule per cell.

## Workbook-wide settings

`password`, `protection`, `properties`, `defined_names` and `vba_project`
apply to the whole workbook. With the builder they go to the `FastExcel(...)`
constructor, not to `.sheet()`, which raises `TypeError` for them:

```python
FastExcel("locked.xlsx", password="secret").sheet("Data", rows).save()
```

`write_worksheet` and `write_worksheets` take them as ordinary keywords. CSV
output drops them with a warning.

### Protection

`password` locks every sheet with Excel's defaults: cells can be selected and
nothing else. `protection` names what a user may still do:

```python
write_worksheet(
    rows,
    "protected.xlsx",
    autofilter=True,
    protection={"sort": True, "use_autofilter": True, "format_columns": True},
)
```

The keys are `select_locked_cells`, `select_unlocked_cells`, `format_cells`,
`format_columns`, `format_rows`, `insert_columns`, `insert_rows`,
`insert_links`, `delete_columns`, `delete_rows`, `sort`, `use_autofilter`,
`use_pivot_tables`, `edit_scenarios`, `edit_objects` and `contents`. A key
left out keeps Excel's default, so `protection={}` protects with the defaults
and no password. Pass both to get options and a password.

!!! warning "Not encryption"

    The cells are stored as plain text. Sheet protection stops casual edits,
    not someone who wants the data.

### Document properties

```python
write_worksheet(
    rows,
    "props.xlsx",
    properties={
        "title": "Q4 sales",
        "author": "Finance",
        "company": "Acme",
        "custom": {"Department": "Ops", "Approved": True, "Run": 2026},
    },
)
```

These are what Excel shows under File > Info: `title`, `subject`, `author`,
`manager`, `company`, `category`, `keywords`, `comment`, `status` and
`hyperlink_base`. `custom` adds named properties.

??? note "Custom property values"

    Each is a `str`, `float`, `bool`, `date`, `datetime`, or an `int` that
    fits in 32 bits, which is all a custom property holds. A larger int raises
    `ValueError` rather than being rounded, as do a NaN or infinite float, a
    value of any other type, and an empty name. A `datetime` is stored to the second in UTC: an aware one
    is converted, a naive one is taken as UTC.

### Macros and buttons

A workbook can carry VBA macros taken from an existing `.xlsm`: extract its
`vbaProject.bin` (the `vba_extract.py` script that ships with XlsxWriter does
this) and pass the path. A button runs one of its macros:

```python
(
    FastExcel("report.xlsm", vba_project="vbaProject.bin")
    .sheet("Data", rows, buttons=[
        {"macro": "refresh", "caption": "Refresh", "row": 1, "col": 6, "width": 100},
    ])
    .save()
)
```

- The file must be named `.xlsm`, since Excel refuses macros in any other; a
  path that is not is refused before anything is written. The reverse holds
  too: an `.xlsm` path without `vba_project` raises, so pass one or save as
  `.xlsx`.
- A button takes `macro`, `caption`, `row`, `col`, `width`, `height` (pixels,
  above 0) and `alt_text`. Two at one cell, or an empty `macro`, raise
  `ValueError`.
- Buttons without a `vba_project` warn, since they would have no macro to run.
