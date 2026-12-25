# Data sources

`.sheet()` and the `write_*` functions take the same inputs. Pick yours:

=== "Records"

    ```python
    from rustpy_xlsxwriter import FastExcel

    rows = [
        {"name": "Alice", "score": 88.5},
        {"name": "Bob", "score": 92.3},
        {"name": "Cici", "score": 79.0},
    ]
    FastExcel("records.xlsx").sheet("Data", rows).save()
    ```

=== "pandas"

    ```python
    import pandas as pd
    from rustpy_xlsxwriter import FastExcel

    df = pd.DataFrame({"name": ["Alice", "Bob", "Cici"], "score": [88.5, 92.3, 79.0]})
    FastExcel("pandas.xlsx").sheet("Data", df).save()
    ```

=== "polars"

    ```python
    import polars as pl
    from rustpy_xlsxwriter import FastExcel

    df = pl.DataFrame({"name": ["Alice", "Bob", "Cici"], "score": [88.5, 92.3, 79.0]})
    FastExcel("polars.xlsx").sheet("Data", df).save()
    ```

=== "pyarrow"

    ```python
    import pyarrow as pa
    from rustpy_xlsxwriter import FastExcel

    table = pa.table({"name": ["Alice", "Bob", "Cici"], "score": [88.5, 92.3, 79.0]})
    FastExcel("arrow.xlsx").sheet("Data", table).save()
    ```

The examples below reuse `rows`, `df` and the imports above.

Records take their header from the first record. DataFrames and Arrow tables
are read through the Arrow C Data Interface, and no `.to_pandas()` is needed
for polars. polars frames, Arrow tables and pandas numeric or Arrow-backed
columns are read in place. A pandas `object` column (Python strings, for
instance) is converted by pyarrow first, which copies it. Anything that exposes
`__arrow_c_stream__`, such as a `RecordBatchReader`, works too.

## The pandas index

A pandas index is not written, for xlsx as for CSV: only the columns are. To
keep it, make it a column first:

```python
sales = pd.DataFrame({"region": ["N", "S", "N"], "sales": [1, 2, 3]})
FastExcel("totals.xlsx").sheet("Data", sales.groupby("region").sum().reset_index()).save()
```

??? note "Index edge cases"

    - A data column that shares the index's name is still written.
    - This applies to a pandas DataFrame only. A pyarrow `Table` made with
      `pa.Table.from_pandas` lists the index among its columns, and they are
      written, or picked with `columns`, like any other.

## Selecting columns

`columns` picks and orders the columns to write, without slicing the data in
Python first. It works for xlsx and CSV alike, on every input type, and on
the Arrow path the writer skips the columns left out:

```python
from rustpy_xlsxwriter import FastExcel, write_worksheet

FastExcel("out.xlsx").sheet("Data", rows, columns=["score", "name"]).save()
write_worksheet(df, "out.xlsx", columns=["name"])
```

For `write_worksheets`, `columns` is keyed by sheet name; see
[per-sheet options](../getting-started.md#per-sheet-options).

??? note "Rules"

    - `columns=[]` raises `ValueError`, since there would be nothing to
      write. A `str` raises `TypeError` rather than being read as a list of
      letters (`columns: a list of column names, not a str`); so does one
      given to `index_columns` or `url_columns`.
    - A name that is not in the data, or one listed twice, raises
      `ValueError`. Unlike the styling options, this one decides the shape of
      the file, so a silent drop would hand back something that looks
      complete.
    - A key a record carries outside the list is dropped on purpose.
    - Options keyed by column name refer to the selected columns, and
      `formula_columns` follow them, so a `{row}` formula's column letters
      count from the selection.
    - A column whose type cannot be written is only refused if it is selected.
    - Empty records with `columns` still write that header row, so a table,
      totals row or autofilter behaves as it does for an empty DataFrame.

## Generator streaming

A generator is read lazily, so the rows never sit in memory at once:

```python
def generate():
    for i in range(100_000):
        yield {"id": i, "value": f"row_{i}"}

FastExcel("streamed.xlsx").sheet("Data", generate()).save()
```

!!! tip

    Keep the sheet in [constant-memory mode](../performance.md#constant-memory-mode)
    for very large streamed exports: `dedupe_strings`, a table and filter
    conditions all buffer the sheet, which defeats the point of streaming.

## In-memory buffer

Any writable binary buffer works as the target, which is how a web handler
returns a file without touching the disk:

```python
import io

buf = io.BytesIO()
FastExcel(buf).sheet("Sheet1", rows).save()
xlsx_bytes = buf.getvalue()
```

For CSV into a buffer, pass `output_format="csv"`; see
[CSV and TSV](csv.md).

## Next

- Very large exports, string dedupe and compression:
  [Large files and performance](../performance.md).
- How each type lands in a cell (NaN, big integers, decimals, timezones):
  [Data types and edge cases](data-integrity.md).
