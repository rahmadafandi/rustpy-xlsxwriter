# Examples

Each script is self-contained and writes into `examples/output/` (ignored by
git). Run one from anywhere:

```bash
python examples/01_basic.py
```

`03_dataframe.py` needs pandas and `09_polars.py` needs polars.

## Basics

| Script | Shows |
|---|---|
| [01_basic.py](01_basic.py) | One sheet from a list of dicts |
| [02_multiple_sheets.py](02_multiple_sheets.py) | Several sheets in one file |
| [03_dataframe.py](03_dataframe.py) | A pandas DataFrame |
| [09_polars.py](09_polars.py) | A polars DataFrame |
| [06_generator.py](06_generator.py) | Streaming rows from a generator |
| [05_bytesio.py](05_bytesio.py) | Writing to an in-memory buffer |
| [10_context_manager.py](10_context_manager.py) | `with FastExcel(...)`, saved on exit, skipped on error |
| [14_csv_tsv.py](14_csv_tsv.py) | CSV and TSV output |

## Formatting

| Script | Shows |
|---|---|
| [12_bold_headers.py](12_bold_headers.py) | Bold header row |
| [11_datetime_format.py](11_datetime_format.py) | Date and datetime display formats |
| [16_cell_formats.py](16_cell_formats.py) | `Format` per column and for the header |
| [15_column_widths.py](15_column_widths.py) | Uniform and per-column widths |
| [13_autofit.py](13_autofit.py) | Column auto-fit on and off |
| [04_freeze_panes.py](04_freeze_panes.py) | Frozen header rows and columns |
| [19_conditional_formats.py](19_conditional_formats.py) | Data bars, colour scales, highlight rules |

## Reports

| Script | Shows |
|---|---|
| [17_tables.py](17_tables.py) | An Excel table with a totals row |
| [21_formulas_and_links.py](21_formulas_and_links.py) | Formula columns, totals row, hyperlinks |
| [18_charts.py](18_charts.py) | Column and line charts from sheet columns |
| [20_data_validation.py](20_data_validation.py) | Dropdowns and numeric input rules |
| [22_report_layout.py](22_report_layout.py) | Title cells, rich text, banding, print setup |
| [07_password.py](07_password.py) | Sheets locked against edits with a password |
| [08_full_featured.py](08_full_featured.py) | Several options combined |

[quickstart.ipynb](quickstart.ipynb) walks through the basics in a notebook.

Every option is covered in the [guide](https://rahmadafandi.github.io/rustpy-xlsxwriter/).
