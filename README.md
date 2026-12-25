# RustPy-XlsxWriter

[![PyPI version](https://badge.fury.io/py/rustpy-xlsxwriter.svg)](https://badge.fury.io/py/rustpy-xlsxwriter)
[![Python Versions](https://img.shields.io/pypi/pyversions/rustpy-xlsxwriter.svg)](https://pypi.org/project/rustpy-xlsxwriter/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Downloads](https://pepy.tech/badge/rustpy-xlsxwriter)](https://pepy.tech/project/rustpy-xlsxwriter)
[![CI](https://github.com/rahmadafandi/rustpy-xlsxwriter/actions/workflows/CI.yml/badge.svg)](https://github.com/rahmadafandi/rustpy-xlsxwriter/actions/workflows/CI.yml)
[![Docs](https://img.shields.io/badge/docs-API%20reference-blue)](https://rahmadafandi.github.io/rustpy-xlsxwriter/)
[![Donate](https://img.shields.io/badge/donate-Saweria-orange)](https://saweria.co/rahmadafandi)

Fast Excel and CSV files from Python, written in Rust: about **7–9x faster**
than [XlsxWriter](https://github.com/jmcnamara/XlsxWriter) for Excel, and
**~5x** faster than the `csv` module for records.

```python
from rustpy_xlsxwriter import FastExcel

rows = [{"name": "Alice", "age": 30}, {"name": "Bob", "age": 25}]
FastExcel("people.xlsx").sheet("People", rows).save()
```

**[Documentation](https://rahmadafandi.github.io/rustpy-xlsxwriter/)** · [Getting started](https://rahmadafandi.github.io/rustpy-xlsxwriter/getting-started/) · [API reference](https://rahmadafandi.github.io/rustpy-xlsxwriter/api/) · [Examples](https://github.com/rahmadafandi/rustpy-xlsxwriter/tree/master/examples)

## Installation

```bash
pip install rustpy-xlsxwriter
```

Prebuilt wheels cover CPython 3.10 to 3.15 on Linux (glibc and musl), macOS and
Windows, the free-threaded 3.14t and 3.15t, and PyPy 3.11 and 3.12 on Linux.

## Performance

Single-threaded, against `xlsxwriter` for Excel and the `csv` module for CSV:

| Output | Input | 1M rows: RustPy | Baseline | Speedup |
|---|---|---|---|---|
| Excel | Records (list of dicts) | ~5.94s | ~51.92s | **8.7x** |
| Excel | Pandas DataFrame | ~2.41s | ~18.17s | **7.5x** |
| Excel | Polars DataFrame | ~2.42s | ~17.07s | **7.1x** |
| CSV | Records (generator) | ~0.32s | ~1.53s | **4.8x** |

On free-threaded Python, eight threads write 1M records in 1.63s, 12.1x faster
than `xlsxwriter` on the same threads. The full tables, the concurrency numbers
and how to reproduce them are on the [Performance](https://rahmadafandi.github.io/rustpy-xlsxwriter/performance/) page.

## Features

**Input**: lists of dicts, generators, pandas and polars DataFrames, pyarrow
tables; `str`, `int`, `float`, `bool`, `None`, `Decimal`, dates, times,
timezone-aware datetimes and numpy scalars (a `timedelta`, `bytes` or `complex`
value is refused).

**Output**: `.xlsx`, `.xlsm`, `.csv` and `.tsv`, picked from the extension, to a
path or an in-memory buffer; several sheets per workbook; CSV with a custom
delimiter and an optional byte order mark.

**Formatting**: `Format` per column, header or row; rich text; number and date
formats; column widths and auto-fit; freeze panes; merged ranges; banded rows;
conditional formats (data bars, colour scales, icon sets, rules).

**Reports**: Excel tables; formula columns and totals rows; defined names;
hyperlinks; autofilters; single cells outside the data; data validation.

**Visuals**: charts and chartsheets, sparklines, notes, images, textboxes.

**Layout**: page and print setup, outline groups, sheet view, error-triangle
suppression, sheet protection, document properties, VBA macros and buttons.

**API**: a fluent `FastExcel` builder (also a context manager) and plain
functions (`write_worksheet`, `write_worksheets`, `write_csv`), fully typed with
`py.typed`.

## Quick Start

```python
from rustpy_xlsxwriter import FastExcel

users = [{"name": "Alice", "joined": "2024-01-05"}, {"name": "Bob", "joined": "2024-02-11"}]
orders = [{"user": "Alice", "total": 1200.0}, {"user": "Bob", "total": 85.5}]

(
    FastExcel("report.xlsx")
    .format(float_format="#,##0.00", bold_headers=True)
    .freeze(row=1)
    .sheet("Users", users)
    .sheet("Orders", orders, table=True, totals_row={"total": "sum"})
    .save()
)
```

Everything else (formatting, charts, validation, printing, CSV options) is in
the **[documentation](https://rahmadafandi.github.io/rustpy-xlsxwriter/)**:

| | |
|---|---|
| [Getting started](https://rahmadafandi.github.io/rustpy-xlsxwriter/getting-started/) | install, the builder, the functions, CSV and buffers |
| [Data sources](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/dataframes/) | DataFrames, generators, in-memory buffers |
| [Formatting](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/formatting/) | fonts, widths, banding, freeze panes |
| [Tables and conditional formats](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/tables/) | Excel tables, conditional formats, data validation |
| [Autofilter](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/autofilter/) | filter buttons and applied filters |
| [Formulas and links](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/formulas/) | computed columns, totals rows, hyperlinks |
| [Charts and visuals](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/visuals/) | charts, sparklines, notes, images |
| [Printing and sheet setup](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/layout/) | printing, outline groups, sheet view, protection |
| [Data types and edge cases](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/data-integrity/) | missing values, decimals, dates and timezones |
| [CSV and TSV](https://rahmadafandi.github.io/rustpy-xlsxwriter/guide/csv/) | delimiters, BOM, column selection |
| [API reference](https://rahmadafandi.github.io/rustpy-xlsxwriter/api/) | every function and option |
| [Examples](https://github.com/rahmadafandi/rustpy-xlsxwriter/tree/master/examples) | runnable scripts, one topic each |

## Contributing

Contributions are welcome. [CONTRIBUTING.md](https://github.com/rahmadafandi/rustpy-xlsxwriter/blob/master/CONTRIBUTING.md) covers the setup, the commands CI runs and the release steps.

## Support

If this project saves you time, you can support it on [Saweria](https://saweria.co/rahmadafandi).

## License

This project is licensed under the MIT [License](https://github.com/rahmadafandi/rustpy-xlsxwriter/blob/master/LICENSE).

## Acknowledgements

This project is powered by [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter), [PyO3](https://github.com/pyo3/pyo3), and [maturin](https://github.com/PyO3/maturin).
