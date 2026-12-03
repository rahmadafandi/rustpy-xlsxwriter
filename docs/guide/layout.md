# Sheet layout

## Printing

Excel has about twenty page-setup settings, so they arrive as one mapping
rather than twenty keywords:

```python
write_worksheet(
    rows,
    "report.xlsx",
    page_setup={
        "landscape": True,
        "fit_to_pages": (1, 0),      # one page wide, as many tall as needed
        "repeat_rows": 0,            # header on every printed page
        "margins": {"left": 0.5},    # omitted sides keep Excel's defaults
        "footer": "&RPage &P of &N",
    },
)
```

Keys: `landscape`, `paper_size`, `margins`, `print_area`, `repeat_rows`,
`repeat_columns`, `fit_to_pages`, `scale`, `center_horizontally`,
`center_vertically`, `print_gridlines`, `print_headings`,
`first_page_number`, `header`, `footer`.

`repeat_rows` and `repeat_columns` take an index or a `(first, last)` pair —
the first is what stops a long report losing its header after page one. An
unknown key raises, and so does `scale` together with `fit_to_pages`, which
Excel cannot honour at once. Values Excel would refuse raise `ValueError` too,
rather than being dropped: `scale` outside 10 to 400, a `header` or `footer`
over 255 characters, a negative margin, an inverted `print_area` or repeat
range.

## Outline Grouping

The collapsible `+`/`-` brackets in Excel's margin:

```python
write_worksheet(
    rows,
    "out.xlsx",
    outline={
        "columns": [{"from": "q1", "to": "q3", "collapsed": True}],
        "rows": [{"from": 2, "to": 8}],
    },
)
```

Rows are given by 0-based sheet index, like `row_heights`; columns by header
name, like everything else keyed by column. `symbols_above` and
`symbols_to_left` choose which side the summary sits on.

Row and column groups both keep the sheet in constant-memory mode. Earlier
versions took a sheet with row groups out of it, because the constant-memory
writer in rust_xlsxwriter dropped the outline level and left collapsed rows
hidden with no bracket to reopen them; rust_xlsxwriter 0.105 fixed that.
The sheet's outline level, which Excel sizes the +/- gutter from, is set for
a single level of groups too.

## Sheet View and Error Indicators

```python
write_worksheet(
    rows,
    "out.xlsx",
    sheet_view={"tab_color": "#C00000", "gridlines": False, "zoom": 120},
    ignore_errors=["sku"],
)
```

`sheet_view` covers the screen — `tab_color`, `gridlines`, `zoom`,
`right_to_left`, `hidden`, `selected` — and is kept apart from `page_setup`,
which covers paper. `zoom` is 10 to 400. Hiding the first sheet makes the
first visible one active; hiding every sheet raises, since Excel needs one to
show.

`ignore_errors` removes Excel's green triangles. A list of column names means
`number_stored_as_text`, which is why anyone wants it: an ID, SKU or postcode
column is digits stored as text on purpose and Excel flags every cell. Pass a
dict to name another error — one per column, since Excel allows a single
ignore rule per cell.

## Protection

`password` locks every sheet with Excel's defaults: cells can be selected and
nothing else. `protection` names what a user may still do:

```python
write_worksheet(
    rows,
    "out.xlsx",
    autofilter=True,
    protection={"sort": True, "use_autofilter": True, "format_columns": True},
)
```

The keys are `select_locked_cells`, `select_unlocked_cells`, `format_cells`,
`format_columns`, `format_rows`, `insert_columns`, `insert_rows`,
`insert_links`, `delete_columns`, `delete_rows`, `sort`, `use_autofilter`,
`use_pivot_tables`, `edit_scenarios`, `edit_objects` and `contents`. A key left
out keeps Excel's default, so `protection={}` protects with the defaults and no
password. Pass both to get options and a password.

Neither is encryption. The cells are stored as plain text, and sheet protection
stops casual edits, not someone who wants the data.

## Document properties

```python
write_worksheet(
    rows,
    "out.xlsx",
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
`hyperlink_base`. `custom` adds named properties, each a `str`, `float`,
`bool`, `date`, `datetime`, or an `int` that fits in 32 bits, which is all a
custom property holds; a larger one raises `ValueError` rather than being
rounded, as do a NaN or infinite float and an empty name. A `datetime` is
stored to the second in UTC: an aware one is converted, a naive one is taken
as UTC.

`password`, `protection`, `properties` and `defined_names` are workbook-wide:
on `write_worksheets` and `FastExcel` they apply to every sheet. CSV output
drops them with a warning.

## Macros and buttons

A workbook can carry VBA macros, taken from an existing `.xlsm`: extract its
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

The file must be named `.xlsm`, since Excel refuses macros in any other, and
a path that is not is refused before anything is written. A button takes
`macro`, `caption`, `row`, `col`, `width`, `height` (pixels, above 0) and `alt_text`; two at one
cell raise `ValueError`. Buttons without a `vba_project` warn, since they would
have no macro to run.
`write_worksheet` and `write_worksheets` take `vba_project` and `buttons` too.
