# Formatting

```python
from rustpy_xlsxwriter import FastExcel, Format

rows = [
    {"product": "Widget", "price": 9.5, "qty": 120},
    {"product": "Gadget", "price": 24.0, "qty": 35},
    {"product": "Doohickey", "price": 3.25, "qty": 410},
]

money = Format().set_num_format("$#,##0.00").set_font_color("#006600")
header = Format().set_bold().set_background_color("#1F4E78").set_font_color("white")

(
    FastExcel("formatted.xlsx", autofit=True)
    .freeze(row=1)
    .sheet("Products", rows, header_format=header, column_formats={"price": money})
    .save()
)
```

The examples below reuse `rows` and the imports above.

That covers most reports: a header style, a number format per column, widths
sized to the contents and a frozen header row. The rest of this page goes into
each piece.

## Cell formats

`Format` chains setters for font, fill, border, alignment and number format.
Attach one per column with `column_formats` (by name, or a positional list),
or to the header row with `header_format`.

- Colours take `"#RRGGBB"` or a name such as `"red"`.
- Enum-valued setters take lowercase strings: `set_align("center")`,
  `set_border("thin")`.
- A column's format wins over `float_format` and `datetime_format`.
- `index_columns` makes the named columns bold, like a row label. An unknown
  name warns and is skipped.

!!! warning "Dates need a number format"

    A column format replaces the automatic number format entirely. On a date
    or datetime column, a `Format` without `set_num_format(...)` shows the raw
    Excel serial number. Chain `.set_num_format("yyyy-mm-dd")` (or similar) to
    keep a date display.

For `write_worksheets`, both options are keyed by sheet name; see
[per-sheet options](../getting-started.md#per-sheet-options). The full list of
setters is in the [Formats and rich text](../api/formats.md) reference.

### Rich text

`RichText` puts more than one style in one cell. It is a value, so it goes
wherever a value does: in records, in a DataFrame object column, or in
[`cells`](#single-cells):

```python
from rustpy_xlsxwriter import Format, RichText, write_worksheet

bold = Format().set_bold()
summary = [{"summary": RichText(("Total: ", bold), "5 items")}]
write_worksheet(summary, "rich.xlsx")
```

Each segment is plain text or a `(text, Format)` pair. A column format or the
band fill still applies to the cell as a whole. CSV has no styles and writes
the plain text, `Total: 5 items`.

## Column widths

Columns use Excel's default width unless you ask for something else. Pass
`autofit=True` to the constructor to size them to their contents (this
[buffers the sheet](../performance.md#constant-memory-mode), so prefer explicit
widths for a very large export), or set widths yourself, in Excel character
units:

```python
(
    FastExcel("widths.xlsx")
    .sheet("Uniform", rows, column_width=15)
    .sheet("ByName", rows, column_widths={"product": 22, "qty": 7})
    .sheet("ByPosition", rows, column_widths=[22, 10, 7])
    .save()
)
```

- `column_widths` overrides `column_width` for the columns it names, and
  explicit widths win over `autofit=True`.
- In the positional list (or tuple), `None` skips a column: `[22, None, 7]`
  leaves the second at its default. Positional `column_formats` works the
  same way.
- An unknown name or an out-of-range index warns and is skipped, here and in
  `column_formats`; the warning names the sheet:
  `column_widths on sheet 'S': unknown column 'x', skipped`.
- A width above 255, Excel's maximum, is written as 255.

## Freeze panes

```python
(
    FastExcel("frozen.xlsx")
    .freeze(row=1)                            # every sheet: header row
    .freeze(row=1, col=1, sheet="Details")    # Details: header row and first column
    .sheet("Summary", rows)
    .sheet("Details", rows)
    .save()
)
```

Calls merge field by field: `.freeze(row=1).freeze(col=1)` freezes both. A
sheet's own `row` or `col` overrides the workbook-wide one and inherits the
field it leaves out.

## Row layout

Crosstab and summary reports need structure above and across the data rows:
banners, rules under the header, alternating fills. All of it is declared up
front, per sheet:

```python
banner = Format().set_bold().set_align("center").set_background_color("#DDEBF7")
under_header = Format().set_border_bottom("thin")

(
    FastExcel("crosstab.xlsx")
    .sheet(
        "Survey",
        rows,
        header_row=1,  # (1)!
        merge_ranges=[(0, 1, 0, 2, "Numbers", banner)],  # (2)!
        row_heights={0: 28, 1: 22},  # (3)!
        row_formats={1: under_header},  # (4)!
        banded_rows="#F2F2F2",  # (5)!
    )
    .save()
)
```

1.  The header goes on row 1 (0-based), leaving row 0 free for banners. Data
    starts on the row after the header. A `header_row` past Excel's last
    row raises `ValueError`.
2.  `(first_row, first_col, last_row, last_col, value[, format])`, as a
    tuple or a list. Here
    "Numbers" spans B1:C1, above the `price` and `qty` headers. `value` takes
    anything a [`cells`](#single-cells) value does, or `None` for a blank.
3.  `{row_index: height}` in points, 0 to 409.
4.  `{row_index: Format}`: a rule under the header, or above a totals row. A
    cell with its own format (bold header, a band, a number format) gets the
    row format merged in.
5.  Background colour for every other data row.

!!! warning "Merges go above the header"

    Sheets are written row by row, and a row that has been written cannot be
    revisited. So a merge range that reaches `header_row` or below raises
    `ValueError`, telling you what to raise `header_row` to, rather than
    silently losing the banner.

??? note "Why `banded_rows` and not a row format"

    A cell carrying its own format ignores the row's, so shading a row with a
    row format leaves holes in exactly the columns that have a number format.
    `banded_rows` shades each cell instead, so float, integer, boolean,
    datetime and explicitly formatted columns all stay banded. That costs
    roughly 20% write time; leave it off when you don't need it.

For `write_worksheets`, every option on this page is keyed by sheet name; see
[per-sheet options](../getting-started.md#per-sheet-options). The totals row
has its own `totals_format`, since its row index depends on how much data
there was; see [Totals row](formulas.md#totals-row).

## Single cells

A title, a date stamp or a signature line goes in `cells`, keyed by A1
reference. Leave room for them with `header_row`:

```python
import datetime

(
    FastExcel("titled.xlsx")
    .sheet(
        "Report",
        rows,
        header_row=2,
        cells={
            "A1": {"value": "Sales report", "format": Format().set_bold()},
            "A2": datetime.date.today(),
            "F1": {"formula": "=SUM(B4:B6)", "note": "sum of prices"},
        },
    )
    .save()
)
```

A value is text, `RichText`, a number, a bool, a date, a `datetime.time`
(a real time cell, shown `hh:mm:ss`) or `None`. Text is never
read as a formula, so a formula goes under `formula`. The dict form also takes
`format` and `note`. A cell, a merge value or a header that sits in a date
column keeps the General format, so a number there is not shown as a date;
only data cells take `datetime_format`. That holds for a cell below the data
on a `row_formats` row too: it gets the row format, not the date format.

??? note "Where a cell may go"

    - Cells on or above the header row keep
      [constant-memory mode](../performance.md#constant-memory-mode).
    - A cell below the header row, beside or under the data, is written after
      the data, and the sheet is buffered to make that possible.
    - A cell on the header or the data itself, totals row included, raises
      `ValueError`, since one would overwrite the other.
    - A cell inside a merged range raises too, since the merge would hide it;
      give the merge that value instead.

## Next

- Excel tables, conditional formats and dropdowns:
  [Tables and conditional formats](tables.md).
- Filter buttons: [Autofilter](autofilter.md).
- A complete printable report with a title, rich text, banding and page
  setup: [Printing and sheet setup](layout.md#a-complete-report).
