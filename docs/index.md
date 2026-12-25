# RustPy-XlsxWriter

Fast Excel and CSV files from Python, written in Rust on top of
[rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter).

```python
from rustpy_xlsxwriter import FastExcel

FastExcel("report.xlsx").sheet("Sheet1", records).save()
```

- **About 7–9x faster than XlsxWriter** for Excel, about 5x faster than the
  `csv` module for records, and about 12x faster than `pandas.to_csv`. See
  [Performance](performance.md).
- **Records, generators, pandas, polars and Arrow** as input; DataFrames are
  read through Arrow without copying.
- **The Excel features reports need**: formats, tables, formulas and totals,
  charts, conditional formats, validation, print setup, notes and images.
- **Typed**: ships `py.typed`, so mypy and Pyright check every option.

```bash
pip install rustpy-xlsxwriter
```

## Where to go next

- **[Getting started](getting-started.md)**: install, the first file, the builder and the functions
- **[Data sources](guide/dataframes.md)**: DataFrames, generators, buffers, very large files
- **[Formatting](guide/formatting.md)**: fonts, colours, widths, banding, tables, conditional formats
- **[Formulas and links](guide/formulas.md)**: computed columns, totals, defined names, hyperlinks
- **[Charts and visuals](guide/visuals.md)**: charts, sparklines, notes, images, textboxes
- **[Sheet layout](guide/layout.md)**: printing, outline groups, sheet view, protection, macros
- **[Data integrity](guide/data-integrity.md)**: validation, missing values, big integers, dates and timezones
- **[CSV and TSV](guide/csv.md)**: delimiters, BOM, column selection
- **[API reference](api/index.md)**: every function and option
