# Getting started

## Install

```bash
pip install rustpy-xlsxwriter
```

Prebuilt wheels cover CPython 3.10 to 3.15 on Linux (glibc and musl), macOS and
Windows, and the free-threaded 3.14t and 3.15t, so no Rust toolchain is needed.
PyPy 3.11 and 3.12 get Linux wheels too, but a PyPy wheel only installs on the
PyPy release it was built with; a newer PyPy builds from source. pandas, polars
and pyarrow are optional: install them only if you write DataFrames.

## Your first file

```python
from rustpy_xlsxwriter import FastExcel

rows = [
    {"name": "Alice", "age": 30, "city": "Jakarta"},
    {"name": "Bob", "age": 25, "city": "Bandung"},
    {"name": "Cici", "age": 41, "city": "Surabaya"},
]

FastExcel("people.xlsx").sheet("People", rows).save()
```

The keys of the first record become the header row, and each record becomes a
row. Numbers, booleans, dates and `None` keep their types in Excel.

## What you can write

`.sheet()` takes any of these as data:

- a list of dicts, or any iterable of them, including a generator, which is
  read lazily so a million rows never sit in memory at once;
- a pandas or polars `DataFrame`, read through Arrow (numeric columns in
  place; a pandas `object` column is converted first, which copies it);
- a pyarrow `Table` or anything exposing the Arrow C stream interface.

A single dict, a `str` or `bytes` raises `TypeError` rather than being read as
a sequence of keys or characters: wrap one row as `[row]`. So does a pyarrow
`Array` or `ChunkedArray`, which is one column: pass a `Table` or
`RecordBatch`.

```python
import pandas as pd

df = pd.DataFrame({"sku": ["A1", "B2"], "price": [9.5, 12.0]})
FastExcel("stock.xlsx").sheet("Stock", df).save()
```

More in [Data sources](guide/dataframes.md).

## Builder options

Options live at three levels:

| Where | Applies to | Examples |
|---|---|---|
| `FastExcel(...)` | the whole workbook | `autofit`, `password`, `properties`, `compression_level` |
| `.format()` and `.freeze()` | every sheet, as a default | `float_format`, `bold_headers`, `freeze(row=1)` |
| `.sheet(...)` | that sheet only | `column_formats`, `table`, `charts` |

```python
from rustpy_xlsxwriter import FastExcel, Format

users = [{"name": "Alice", "age": 30}, {"name": "Bob", "age": 25}]
orders = [{"id": 1, "total": 120.5}, {"id": 2, "total": 75.0}]

(
    FastExcel("report.xlsx", autofit=True)
    .format(float_format="#,##0.00", bold_headers=True)
    .freeze(row=1)
    .sheet("Users", users)
    .sheet("Orders", orders, column_formats={"total": Format().set_bold()}, table=True)
    .save()
)
```

The examples below reuse `users`, `orders` and the imports above.

Used as a context manager, `FastExcel` saves when the block ends and writes
nothing if the block raises:

```python
with FastExcel("report.xlsx") as f:
    f.sheet("Users", users)
```

A warning raised by `save()`, or when the block ends, points at your own line
of code, so warning filters and `-W error` treat it as yours.

Every option is listed in the [option cheat sheet](cheat-sheet.md).

## CSV, TSV and buffers

The output format follows the file extension:

```python
FastExcel("users.csv").sheet("Users", users).save()
FastExcel("users.tsv").sheet("Users", users).save()
```

A buffer has no extension, so name the format, or leave it out for xlsx:

```python
import io

buf = io.BytesIO()
FastExcel(buf, output_format="csv").sheet("Users", users).save()
data = buf.getvalue()   # bytes, ready for an HTTP response
```

That is how a web handler returns a file without touching the disk. See
[CSV and TSV](guide/csv.md) for delimiters and the byte order mark.

??? note "File objects"

    - `FastExcel` takes any object with a `write(bytes)` method, not only
      `io.BytesIO` or an open file.
    - A raw file object (`io.RawIOBase`) that takes fewer bytes than offered
      is handed the rest. One that reports more bytes than it was given, or
      returns a bool, raises `OSError`; one that returns `None` (it would
      block) raises `BlockingIOError` with `characters_written` set. Any other
      writer is called once per chunk and must
      take all of it, as `io.BufferedIOBase` requires.
    - A file opened in text mode (`"w"`), or an `io.StringIO`, raises
      `TypeError` for xlsx and CSV alike: open it with `"wb"`.
    - A second `save()` into the same buffer raises `RuntimeError`, after a
      successful save as well and for xlsx too, since it would append a second
      copy. Build a new `FastExcel`, or save to a fresh buffer.
    - A CSV save into a buffer that failed part-way cannot be retried. A failed
      xlsx save can, after a data error, say, since nothing reached the
      buffer. One where the buffer's own `write()` raised `OSError` cannot,
      as the buffer may hold part of the file, and neither can one whose data
      was a generator or Arrow stream, since it has been read.

## Functions instead of the builder

The builder calls these underneath. `write_worksheet` and `write_worksheets`
take the `.sheet()` and `.format()` options plus the workbook ones (`password`,
`autofit`, `compression_level`, `properties`, `protection`, `defined_names`,
`vba_project`) as keywords, freeze panes as `freeze_row`/`freeze_col`
(`write_worksheet`) or `freeze_panes` (`write_worksheets`), and always write
xlsx. `output_format`, `bom`, `header` and
`sanitize_formulas` are `FastExcel` options (`write_csv` takes the last three);
see the [cheat sheet](cheat-sheet.md) for the full list. A `.csv` or `.tsv`
path given to `write_worksheet` or `write_worksheets` warns, since the file
would still be xlsx.

```python
from rustpy_xlsxwriter import write_csv, write_worksheet, write_worksheets

write_worksheet(users, "users.xlsx", sheet_name="Users")
write_worksheets([("Users", users), ("Orders", orders)], "report.xlsx")
write_csv(users, "users.csv", delimiter=";")
```

### Per-sheet options in `write_worksheets` {#per-sheet-options}

`write_worksheets` writes several sheets in one call, so a per-sheet option
such as `column_formats`, `column_widths` or `dedupe_strings` takes a dict
keyed by sheet name. The key `"general"` is the fallback for every sheet not
named:

```python
write_worksheets(
    [("Users", users), ("Orders", orders)],
    "report.xlsx",
    column_width={"general": 12, "Orders": 20},
)
```

A key that names no sheet warns and is ignored. Keys match the sheet name
exactly, case included. In `freeze_panes`, `None` for a sheet means no pane
there, so `freeze_panes={"general": {"row": 1}, "Notes": None}` freezes every
sheet but `Notes`. The guide pages link here instead of repeating this.

## Type checking

The package ships `py.typed` and full stubs, so mypy and Pyright check every
call, including the keys of dict-valued options such as `page_setup`:

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet(users, "out.xlsx", page_setup={"landscape": True})
```

A typo is caught before the code runs:

```text
write_worksheet(users, "out.xlsx", page_setup={"landscap": True})
# mypy: error: Argument "page_setup" to "write_worksheet" has incompatible type
#       "dict[str, bool]"; expected "PageSetup | None"  [arg-type]
```

At run time the same typo raises `ValueError`, since an unknown key is never
silently ignored. So does a value of the wrong type, including `True` or
`False` (or a numpy `bool_`) where a number goes, as in
`page_setup={"scale": True}`: a bool is not a number, and the message says
so (`'scale' has the wrong type: expected a number, not True`). That holds for
every dict option and for `header_row`, `freeze_row`/`freeze_col`,
`freeze_panes`, `column_width(s)`, `row_heights`, `row_formats` keys, merge
coordinates and `compression_level`. The numeric `Format` setters, such as
`set_font_size(True)`, raise `TypeError` instead. Where a flag goes, a numpy
`bool_` is accepted: `table=np.True_`.

The stubs accept any mapping or sequence for an option. At run time a
dict-valued option must be a `dict`, and a positional one a `list` or `tuple`.

## Next steps

- [Data sources](guide/dataframes.md) is the first guide page: DataFrames,
  generators and column selection.
- The [examples](https://github.com/rahmadafandi/rustpy-xlsxwriter/tree/master/examples)
  are runnable scripts, one topic each.

!!! info "Free-threaded Python"

    Python 3.14 ships an officially supported free-threaded build. It is a
    separate interpreter, `python3.14t`, so you install it on purpose:

    ```bash
    uv python install 3.14t
    uv venv --python 3.14t
    uv pip install rustpy-xlsxwriter   # picks the cp314t wheel
    ```

    `sys._is_gil_enabled()` returns `False` on it. The API is the same; what it
    buys is in [Performance](performance.md#concurrency). Polars has no
    free-threaded wheel yet; pandas, pyarrow and records all work.
