# RustPy-XlsxWriter

Fast Excel and CSV files from Python, written in Rust on top of
[rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter).

```bash
pip install rustpy-xlsxwriter
```

```python
from rustpy_xlsxwriter import FastExcel

records = [
    {"name": "Alice", "age": 30},
    {"name": "Bob", "age": 25},
]

FastExcel("report.xlsx").sheet("Sheet1", records).save()
```

<div class="grid cards" markdown>

-   **About 7 to 9x faster than XlsxWriter**

    ---

    About 5x faster than the `csv` module for records, and about 12x faster
    than `pandas.to_csv`.

    [Performance](performance.md)

-   **Records, DataFrames and Arrow**

    ---

    Lists of dicts, generators, pandas, polars and pyarrow. DataFrames are
    read through Arrow without copying.

    [Data sources](guide/dataframes.md)

-   **The Excel features reports need**

    ---

    Formats, tables, formulas and totals, charts, conditional formats,
    validation, print setup, notes and images.

    [Formatting](guide/formatting.md)

-   **Typed**

    ---

    Ships `py.typed`, so mypy and Pyright check every option, including the
    keys of dict-valued ones.

    [Option cheat sheet](cheat-sheet.md)

</div>

## Where to go next

<div class="grid cards" markdown>

-   [**Getting started**](getting-started.md)

    Install, the first file, the builder and the functions.

-   [**Data sources**](guide/dataframes.md)

    DataFrames, generators, buffers, column selection.

-   [**Formatting**](guide/formatting.md)

    Fonts, colours, widths, freeze panes, banding, merged headers.

-   [**Tables and conditional formats**](guide/tables.md)

    Excel tables, data bars, colour scales, dropdowns and validation.

-   [**Autofilter**](guide/autofilter.md)

    Filter buttons, and filters that open already applied.

-   [**Formulas and links**](guide/formulas.md)

    Computed columns, totals, defined names, hyperlinks.

-   [**Charts and visuals**](guide/visuals.md)

    Charts, sparklines, notes, images, textboxes.

-   [**Printing and sheet setup**](guide/layout.md)

    Page setup, outline groups, sheet view, protection, macros.

-   [**CSV and TSV**](guide/csv.md)

    Delimiters, the byte order mark, appending.

-   [**Data types and edge cases**](guide/data-integrity.md)

    Missing values, big integers, decimals, dates and timezones.

-   [**Large files and performance**](performance.md)

    Benchmarks, constant-memory mode, compression level.

-   [**API reference**](api/index.md)

    Every function and option, from the docstrings.

</div>
