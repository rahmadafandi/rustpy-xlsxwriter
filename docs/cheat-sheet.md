# Option cheat sheet

Every option on one page, with a link to where the guide explains it. The
full signatures and types are in the [API reference](api/index.md).

`write_worksheet` and `write_worksheets` take, as keywords, the `.sheet()`
options, the `.format()` options and these constructor options: `password`,
`autofit`, `compression_level`, `properties`, `protection`, `defined_names` and
`vba_project`. Freeze panes is `freeze_row` and `freeze_col` on
`write_worksheet`, and `freeze_panes` on `write_worksheets`, which also takes
`chartsheets` and keys its per-sheet options by sheet name; see
[per-sheet options](getting-started.md#per-sheet-options). Both always write
xlsx: `output_format`, `bom`, `header` and `sanitize_formulas` are
`FastExcel` options (`write_csv` takes the last three).

## `FastExcel.sheet()`

`.sheet(name, data, **options)`. `data` is a list or generator of dicts, a
pandas or polars DataFrame, or an Arrow table; see
[Data sources](guide/dataframes.md).

| Option | What it does | Guide |
|---|---|---|
| `columns` | Pick and order the columns to write | [Selecting columns](guide/dataframes.md#selecting-columns) |
| `column_width` | One width for every column | [Column widths](guide/formatting.md#column-widths) |
| `column_widths` | Width per column, by name or position | [Column widths](guide/formatting.md#column-widths) |
| `column_formats` | A `Format` per column | [Cell formats](guide/formatting.md#cell-formats) |
| `header_format` | A `Format` for the header row | [Cell formats](guide/formatting.md#cell-formats) |
| `header_row` | 0-based row of the header; leaves room above | [Row layout](guide/formatting.md#row-layout) |
| `merge_ranges` | Merged cells above the header | [Row layout](guide/formatting.md#row-layout) |
| `row_heights` | Height per row, in points | [Row layout](guide/formatting.md#row-layout) |
| `row_formats` | A `Format` for a whole row | [Row layout](guide/formatting.md#row-layout) |
| `banded_rows` | Fill colour for every other data row | [Row layout](guide/formatting.md#row-layout) |
| `cells` | Single cells by A1 reference: titles, stamps | [Single cells](guide/formatting.md#single-cells) |
| `table` | Turn the data into an Excel table | [Excel tables](guide/tables.md#excel-tables) |
| `conditional_formats` | Data bars, colour scales, highlight rules | [Conditional formatting](guide/tables.md#conditional-formatting) |
| `data_validations` | Dropdowns and input rules | [Data validation](guide/tables.md#data-validation) |
| `autofilter` | Filter buttons, optionally with a filter applied | [Autofilter](guide/autofilter.md) |
| `formula_columns` | Computed columns after the data | [Formula columns](guide/formulas.md#formula-columns) |
| `totals_row` | Aggregates in a row below the data | [Totals row](guide/formulas.md#totals-row) |
| `totals_label` | Text in the first cell of the totals row | [Totals row](guide/formulas.md#totals-row) |
| `totals_format` | A `Format` for the totals row | [Totals row](guide/formulas.md#totals-row) |
| `url_columns` | Columns whose text becomes clickable links | [Hyperlinks](guide/formulas.md#hyperlinks) |
| `charts` | Charts built from the sheet's columns | [Charts](guide/visuals.md#charts) |
| `sparklines` | A one-cell chart per row | [Sparklines](guide/visuals.md#sparklines) |
| `notes` | A note on a column's header cell | [Notes and images](guide/visuals.md#notes-and-images) |
| `note_columns` | A note per row, from another column | [Notes and images](guide/visuals.md#notes-and-images) |
| `images` | Images placed by row and column | [Notes and images](guide/visuals.md#notes-and-images) |
| `textboxes` | Floating text boxes | [Textboxes](guide/visuals.md#textboxes) |
| `buttons` | Buttons that run a VBA macro | [Macros and buttons](guide/layout.md#macros-and-buttons) |
| `page_setup` | Paper, orientation, fit, headers and footers | [Printing](guide/layout.md#printing) |
| `outline` | Collapsible row and column groups | [Outline grouping](guide/layout.md#outline-grouping) |
| `sheet_view` | Tab colour, gridlines, zoom, hidden | [Sheet view](guide/layout.md#sheet-view-and-error-indicators) |
| `ignore_errors` | Hide Excel's green error triangles | [Sheet view](guide/layout.md#sheet-view-and-error-indicators) |
| `dedupe_strings` | Store repeated strings once | [String deduplication](performance.md#string-deduplication) |

## `FastExcel(...)` constructor

`FastExcel(target, **options)`. `target` is a path or a writable binary
buffer.

| Option | What it does | Guide |
|---|---|---|
| `output_format` | `"xlsx"`, `"csv"` or `"tsv"`; overrides the extension | [Choosing the format](guide/csv.md#choosing-the-format) |
| `autofit` | Size columns to their contents | [Column widths](guide/formatting.md#column-widths) |
| `columns` | Default column selection for every sheet | [Selecting columns](guide/dataframes.md#selecting-columns) |
| `compression_level` | Zip level 1 to 9, default 6 | [Compression level](performance.md#compression-level) |
| `password` | Protect every sheet (not encryption) | [Protection](guide/layout.md#protection) |
| `protection` | What a user may still do on a protected sheet | [Protection](guide/layout.md#protection) |
| `properties` | Title, author and other document properties | [Document properties](guide/layout.md#document-properties) |
| `defined_names` | Named ranges and formulas | [Defined names](guide/formulas.md#defined-names) |
| `vba_project` | A `vbaProject.bin` with macros | [Macros and buttons](guide/layout.md#macros-and-buttons) |
| `bom` | CSV only: UTF-8 byte order mark for Excel | [Byte order mark](guide/csv.md#excel-on-windows-and-the-byte-order-mark) |
| `header` | CSV only: write the header row | [Columns, header and appending](guide/csv.md#columns-header-and-appending) |
| `sanitize_formulas` | CSV only: neutralise formula injection | [Formula injection](guide/csv.md#formula-injection) |

`write_csv` also takes `delimiter`, for any single-character delimiter.

## `.format()` and `.freeze()`

Defaults for every sheet in the workbook.

| Call | Option | What it does | Guide |
|---|---|---|---|
| `.format()` | `float_format` | Number format for floats, such as `"#,##0.00"` | [Cell formats](guide/formatting.md#cell-formats) |
| | `datetime_format` | Number format for datetimes | [Dates](guide/data-integrity.md#dates-times-and-timezones) |
| | `bold_headers` | Bold header row | [Cell formats](guide/formatting.md#cell-formats) |
| | `index_columns` | Columns to render bold | [Cell formats](guide/formatting.md#cell-formats) |
| | `na_rep` | Text for missing values | [Missing values](guide/data-integrity.md#missing-values-nan-and-infinity) |
| | `inf_value` | Text for infinity | [Missing values](guide/data-integrity.md#missing-values-nan-and-infinity) |
| `.freeze()` | `row`, `col` | Freeze panes above the row, left of the column | [Freeze panes](guide/formatting.md#freeze-panes) |
| | `sheet` | Apply to one sheet only | [Freeze panes](guide/formatting.md#freeze-panes) |

## Other builder methods

| Method | What it does | Guide |
|---|---|---|
| `.chartsheet(name, source, chart)` | A tab that is only a chart | [Chartsheets](guide/visuals.md#chartsheets) |
| `.save()` | Write the file; a `with` block calls it for you | [Builder options](getting-started.md#builder-options) |
