# Getting started

## Install

```bash
pip install rustpy-xlsxwriter
```

Prebuilt wheels cover CPython 3.9+ on Linux (glibc and musl), macOS and
Windows, and PyPy on Linux, so no Rust toolchain is needed. pandas and polars
are optional: install them only if you write DataFrames.

### Free-threaded Python

Python 3.14 ships an officially supported free-threaded build. It is a separate
interpreter, `python3.14t`, so you install it on purpose:

```bash
uv python install 3.14t
uv venv --python 3.14t
uv pip install rustpy-xlsxwriter   # picks the cp314t wheel
```

`sys._is_gil_enabled()` returns `False` on it. The API is the same; what it
buys is in [Performance](performance.md#concurrency).

## Your first file

```python
from rustpy_xlsxwriter import FastExcel

rows = [
    {"name": "Alice", "age": 30, "city": "Jakarta"},
    {"name": "Bob", "age": 25, "city": "Bandung"},
]

FastExcel("people.xlsx").sheet("People", rows).save()
```

The keys of the first record become the header row, and each record becomes a
row. Numbers, booleans, dates and `None` keep their types in Excel.

## What you can write

`.sheet()` takes any of these as data:

- a list of dicts, or any iterable of them, including a generator, which is
  read lazily so a million rows never sit in memory at once;
- a pandas or polars `DataFrame`, read through Arrow without copying;
- a pyarrow `Table` or anything exposing the Arrow C stream interface.

```python
import pandas as pd

df = pd.DataFrame({"sku": ["A1", "B2"], "price": [9.5, 12.0]})
FastExcel("stock.xlsx").sheet("Stock", df).save()
```

More in [Data sources](guide/dataframes.md).

## Builder options

Workbook-wide settings go to the constructor, defaults for every sheet go to
`.format()` and `.freeze()`, and anything for one sheet goes to `.sheet()`:

```python
from rustpy_xlsxwriter import FastExcel, Format

(
    FastExcel("report.xlsx", autofit=True)
    .format(float_format="#,##0.00", bold_headers=True)
    .freeze(row=1)
    .sheet("Users", users)
    .sheet("Orders", orders, column_formats={"total": Format().set_bold()}, table=True)
    .save()
)
```

Used as a context manager, `FastExcel` saves when the block ends and writes
nothing if the block raises:

```python
with FastExcel("report.xlsx") as f:
    f.sheet("Users", users)
```

Every `.sheet()` option is listed in the [API reference](api/index.md).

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
```

That is how a web handler returns a file without touching the disk. See
[CSV and TSV](guide/csv.md) for delimiters and the byte order mark.

## Functions instead of the builder

The builder calls these underneath, and they take the same options:

```python
from rustpy_xlsxwriter import write_csv, write_worksheet, write_worksheets

write_worksheet(users, "users.xlsx", sheet_name="Users")
write_worksheets([("Users", users), ("Orders", orders)], "report.xlsx")
write_csv(users, "users.csv", delimiter=";")
```

For `write_worksheets`, a per-sheet option is a dict keyed by sheet name, with
`"general"` as the fallback for every sheet.

## Type checking

The package ships `py.typed` and full stubs, so mypy and Pyright check every
call, including the keys of dict-valued options such as `page_setup`.

## Next steps

- The [guide](guide/formatting.md) covers each feature in depth.
- The [examples](https://github.com/rahmadafandi/rustpy-xlsxwriter/tree/master/examples)
  are runnable scripts, one topic each.
