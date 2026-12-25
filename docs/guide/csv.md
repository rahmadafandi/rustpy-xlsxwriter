# CSV and TSV

```python
from rustpy_xlsxwriter import FastExcel, write_csv

rows = [
    {"sku": "A1", "name": "Café au lait", "qty": 3},
    {"sku": "B2", "name": "Tea", "qty": 10},
    {"sku": "C3", "name": "Juice", "qty": 0},
]

FastExcel("output.csv").sheet("Sheet1", rows).save()   # format from the extension
FastExcel("output.tsv").sheet("Sheet1", rows).save()
write_csv(rows, "semicolon.csv", delimiter=";")        # any other delimiter
```

The examples below reuse `rows` and the imports above.

The same inputs as for Excel work here: records, generators, DataFrames and
Arrow tables; DataFrames go through Arrow. A CSV or TSV file holds a single
sheet, so a second sheet raises `ValueError` at `save()`.

## Choosing the format

`output_format` accepts `"xlsx"`, `"csv"` or `"tsv"`, in any case, and overrides the
extension, so a `.txt` target can hold CSV. A buffer has no extension, so
name the format there; this is how a web handler returns CSV without touching
the disk:

```python
import io

buf = io.BytesIO()
FastExcel(buf, output_format="csv").sheet("Sheet1", rows).save()
csv_bytes = buf.getvalue()
```

A file object with a `.name`, such as one from `open("out.csv", "wb")`,
takes its format from that name. A file opened in text mode (`"w"`) raises
`TypeError`, for xlsx too: open it with `"wb"`. More on file objects under
[CSV, TSV and buffers](../getting-started.md#csv-tsv-and-buffers).

For a delimiter other than `,` or tab, call `write_csv` directly.

??? note "Quoting and delimiter rules"

    - A field that contains the delimiter, a quote or a line break is quoted.
    - A quote, a line break, a letter, a digit, or one of `.`, `-`, `+` and `:`
      (which numbers, dates and times hold) as the delimiter raises
      `ValueError`, since no reader could split such a file back into fields.
    - In a one-column file an empty field is written as `""`, as pandas and
      Python's `csv` module do: left bare it would be a blank line, which
      readers skip.

## Excel on Windows and the byte order mark

A UTF-8 CSV without a BOM opens in Excel as the system code page, which turns
every non-ASCII character into mojibake. `bom=True` fixes it:

```python
write_csv(rows, "excel-friendly.csv", bom=True)   # "Café" stays "Café" in Excel
```

Off by default, so output stays byte-identical for anything that parses it.

## Columns, header and appending

`columns` picks and orders the columns; it works the same as for Excel, see
[Selecting columns](dataframes.md#selecting-columns). `header=False` leaves
the header row out:

```python
write_csv(rows, "subset.csv", columns=["sku", "qty"])
write_csv(rows, "no-header.csv", header=False)
```

`header=False` does not make the write append. A path is always overwritten,
so appending means opening the file yourself:

```python
more_rows = [{"sku": "D4", "name": "Water", "qty": 7}]

with open("subset.csv", "ab") as fh:
    write_csv(more_rows, fh, columns=["sku", "qty"], header=False)
```

## Formula injection

`sanitize_formulas=True` prefixes a single quote to any text field that starts
with `=`, `+`, `-`, `@`, a tab or a carriage return, so a spreadsheet opens it
as text instead of running it as a formula. Use it for CSV files built from user input:

```python
write_csv([{"comment": "=HYPERLINK(\"http://evil\")"}], "safe.csv", sanitize_formulas=True)
```

## Excel-only options are dropped

CSV carries no formatting, so every Excel-only option is dropped:
`float_format`, `column_formats`, `header_format`, freeze panes, merges,
banding, row heights and formats, `password`, `dedupe_strings` and the rest.
Only `delimiter`, `sanitize_formulas`, `bom`, `columns`, `header`, `na_rep`
and `inf_value` apply. Switching a target from `.xlsx` to `.csv` would
silently change the output, so the builder warns and names what it discarded:

```python
FastExcel("styled.csv").format(float_format="0.00").sheet("S", rows).save()
# UserWarning: CSV/TSV output ignores Excel-only options: float_format. ...
```

The data is still written correctly; only the styling is gone. The reverse
warns too: `header=False`, `bom=True` or `sanitize_formulas=True` on an xlsx
target is ignored, and the builder says so.

??? note "Numbers, dates and empty column lists"

    - A float32 or float16 value is written with its short text, `0.1`
      rather than `0.10000000149011612`. In xlsx it is stored as that short
      decimal too, from a DataFrame column or a numpy scalar in a record.
    - An Arrow `date64` value that falls on a whole day is written as a date.
    - Data that has no columns, such as an empty `DataFrame`, raises
      `ValueError`, since there would be nothing to write; in xlsx it writes
      an empty sheet. `columns=[]` raises `ValueError` in both formats. An
      empty list of records writes an empty file, or just the header with
      `columns=[...]`.

## Large files

Writing to a path streams: rows go to disk in 64 KiB pieces as they are
produced, so a multi-gigabyte export needs no more memory than a small one.
Pass a generator to keep the input flat as well:

```python
def generate():
    for i in range(100_000):
        yield {"id": i, "value": i * 2}

write_csv(generate(), "export.csv")
```

A DataFrame that cannot go through Arrow is read 65,536 rows at a time, so it
stays flat too. A file object (a buffer such as `io.BytesIO`, or a file opened
with `"wb"`) gets the output in chunks as well; bytes it has taken cannot be
taken back, so a failed write may leave some rows in it.

An Arrow stream that fails part-way raises its error rather than being read
again, and a `KeyboardInterrupt` or `MemoryError` from it keeps its type. CSV
through Arrow runs with the GIL released, so several exports in threads run
in parallel.

The rows go to a temporary file beside the target, flushed to disk and renamed
onto it when the write finishes, and the directory is synced too. If the write
fails part-way, or is stopped with Ctrl-C, whatever was at the path before is
still there, and a reader never sees half a file. The target keeps its
permissions, and a symlink to a regular file stays a link: the file it points
to is replaced, beside itself.

??? note "Targets written in place"

    A few targets cannot be replaced by a rename and are written through
    directly:

    | Target | Why not renamed |
    |---|---|
    | a hard-linked file | the other links would keep the old content |
    | a file you may not write | it should raise rather than be replaced |
    | a file owned by another user or group | it would become yours |
    | a file in a directory where you may not create files | there is no room for the temporary file |
    | a FIFO, or a device such as `/dev/stdout` | there is nothing to rename |

    For these, a failure part-way empties a regular file, since a truncated
    CSV reads as a complete export with fewer rows, and leaves a FIFO or
    device alone: the error is raised, and rows already sent are not sent a
    second time. The name itself is never removed, so another user's file
    stays theirs.
