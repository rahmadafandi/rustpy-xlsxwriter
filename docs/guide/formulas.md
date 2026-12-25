# Formulas and links

```python
from rustpy_xlsxwriter import FastExcel, Format

rows = [
    {"item": "Laptop", "qty": 2, "price": 1200.0, "link": "https://example.com/laptop"},
    {"item": "Mouse", "qty": 10, "price": 25.5, "link": "https://example.com/mouse"},
    {"item": "Monitor", "qty": 3, "price": 310.0, "link": "https://example.com/monitor"},
]

(
    FastExcel("orders.xlsx")
    .sheet(
        "Orders",
        rows,
        formula_columns={"total": "=B{row}*C{row}"},
        totals_row={"qty": "sum", "total": "sum"},
        totals_label="Total",
        url_columns=["link"],
    )
    .save()
)
```

The examples below reuse `rows` and the imports above.

A computed `total` column, a totals row under the data, and clickable links.
None of it needs a cell range written by hand.

## Formula columns

`formula_columns` appends computed columns after the data. In the formula,
`{row}` becomes that row's sheet row and `{first}` the first data row:

```python
(
    FastExcel("running.xlsx")
    .sheet(
        "Orders",
        rows,
        formula_columns={
            "total": "=B{row}*C{row}",
            "running": "=SUM(E${first}:E{row})",
        },
    )
    .save()
)
```

The text goes to Excel unchanged, so anything Excel accepts works: nested
calls, `SUMIFS`, `INDEX`/`MATCH`, cross-sheet references. Modern functions are
handled for you: the "future" functions (`IFS`, `TEXTJOIN`, `MAXIFS`,
`STDEV.P`, ...) get their required `_xlfn.` prefix, and the dynamic-array ones
(`XLOOKUP`, `UNIQUE`, `SORT`, `FILTER`, ...) get array-formula markup too.

!!! warning "No `{last}` in formula columns"

    Formula cells are written while rows are still streaming, so the final row
    is unknown and `{last}` raises. Use [`totals_row`](#totals-row) for
    whole-column formulas.

!!! warning "A formula column needs its own header"

    Naming it after a data column raises `ValueError`: with two columns under
    one header, `column_formats`, `column_widths` and every other option keyed
    by name would match both.

??? note "What is validated"

    Unbalanced parentheses, quotes or braces, an unclosed `[` and an empty
    formula raise at write time,
    naming the column and echoing the formula. Function names are not
    checked: `LAMBDA` and `LET` bind their own, workbooks carry user-defined
    functions, and Excel keeps adding to the list, so a whitelist would reject
    valid formulas. `=NOTAFUNC(A1)` therefore reaches the file and shows
    `#NAME?` in that cell.

    A `{name}` placeholder the option does not support, such as a misspelled
    `{rw}`, raises `ValueError` listing the ones it does. That holds for every
    formula option: `formula_columns`, the conditional format formulas
    (`icon_set` formula thresholds included) and the data validation formulas
    take `{row}` and `{first}`, and `totals_row` takes `{col}`, `{first}` and
    `{last}`. A [`cells`](formatting.md#single-cells) formula and a defined
    name take none, so a `{row}` there raises too rather than reaching the
    file as written. A placeholder or brace inside a double-quoted string such as
    `"{row}"`, a single-quoted sheet name such as `'{row} data'!A1`, a
    structured reference such as `Table1[{col}]`, or an array constant such
    as `{1,2,3}` is left as written.

    A malformed formula never corrupts the file: it opens and shows an error
    value in the one cell. Validation moves the discovery from "when someone
    opens the report" to "when the export runs".

## Totals row

Aggregate formulas in a row below the data. The ranges come from the rows
actually written:

```python
(
    FastExcel("totals.xlsx")
    .sheet(
        "Orders",
        rows,
        totals_row={"qty": "sum", "price": "average"},
        totals_label="Total",
        totals_format=Format().set_bold().set_border_top("thin"),
    )
    .save()
)
# the qty column gets =SUM(B2:B4)
```

- Aggregates: `sum`, `average` (`avg`/`mean`), `count`, `min`, `max`,
  `product`, `stdev`. An unknown one raises rather than writing a broken
  formula.
- A value starting with `=` is a raw formula, with `{col}` the column letter
  and `{first}`/`{last}` the data range:
  `{"price": "=ROUND(AVERAGE({col}{first}:{col}{last}),2)"}`.
- On a date column, `min`, `max`, `sum` and `average` keep the date format;
  `count`, `product` and `stdev` are shown as General, since a count of dates
  is not a date.
- `totals_format` styles the row. `row_formats` cannot reach it, since its
  index depends on how much data there was.
- The row is skipped when there are no data rows, since the range would be
  empty.
- With an [autofilter](autofilter.md) on the sheet, an aggregate is written
  as `SUBTOTAL(109,B2:B4)` and the like, so rows the filter hides are left
  out of the total. Without one it stays `SUM(...)`. A raw formula is written
  as given.
- Inside an [Excel table](tables.md#totals-row) the row becomes the table's
  own totals row, written as `SUBTOTAL`.

!!! warning "The formulas carry no computed result"

    This library does not evaluate formulas; Excel and LibreOffice do, on
    open. Readers that trust the cached value, such as `pandas.read_excel` or
    `openpyxl` with `data_only=True`, get `None`, not a number. Use the totals
    row for files people open, not for a machine-readable handoff.

## Defined names

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet(
    rows,
    "names.xlsx",
    sheet_name="Data",
    defined_names={
        "Prices": "=Data!$C$2:$C$4",
        "Data!Cutoff": "=Data!$F$1",
    },
    formula_columns={"share": "=C{row}/SUM(Prices)"},
)
```

A name stands in for a range or a formula anywhere a formula can use one, so
`=SUM(Prices)` reads as what it means. A plain key is visible from every
sheet; `"Sheet!name"` scopes it to that sheet. A name Excel would refuse, such
as one starting with a digit or holding a space, raises `ValueError` before
the file is written, as do an empty or unbalanced formula and a
`"Sheet!name"` whose sheet the workbook does not have. Excel matches names
ignoring case, so `"Foo"` and `"FOO"` in one scope raise too, as does a
defined name that is also a [table name](tables.md). Defined names are workbook-wide, so with the builder they
go to the `FastExcel(...)` constructor.

## Hyperlinks

Name the columns that hold links; the cell text stays the URL:

```python
FastExcel("links.xlsx").sheet("Docs", rows, url_columns=["link"]).save()
```

To show another column's text instead of the URL, pass a mapping from the
link column to the display column:

```python
write_worksheet(rows, "links.xlsx", url_columns={"link": "item"})  # shows "Laptop"
```

- Links accept what Excel accepts: `http(s)://`, `mailto:`, and
  `internal:Sheet2!A1` to jump to another sheet.
- Anything Excel would reject (ordinary text, a blank, or a URL past its
  2083-character limit) is written as plain text, so one stray value never
  aborts the export.
- Links keep their banding and column format.

??? note "Display text edge cases"

    An unknown display column warns, naming the sheet, and falls back to showing the URL, so a
    typo costs a label rather than the export. Only a text value is a label:
    a missing one (`None`, `NaN`, `pd.NA`) or a number shows the URL, the same
    for a list of dicts and a DataFrame.

For `write_worksheets`, every option on this page except `defined_names` is
keyed by sheet name; see
[per-sheet options](../getting-started.md#per-sheet-options).

??? example "Full example: `examples/21_formulas_and_links.py`"

    ```python
    --8<-- "examples/21_formulas_and_links.py"
    ```
