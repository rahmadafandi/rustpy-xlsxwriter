# CSV and TSV

## CSV / TSV Output

```python
# Auto-detected from file extension
FastExcel("output.csv").sheet("Sheet1", records).save()
FastExcel("output.tsv").sheet("Sheet1", records).save()

# A buffer has no extension, so name the format — this is how you get CSV
# out of a web handler without touching the filesystem
buf = io.BytesIO()
FastExcel(buf, output_format="csv").sheet("Sheet1", records).save()

# Or use write_csv directly
from rustpy_xlsxwriter import write_csv

write_csv(records, "output.csv")
write_csv(records, "output.csv", delimiter=";")  # custom delimiter
```

`output_format` accepts `"xlsx"`, `"csv"` or `"tsv"` and overrides the
extension, so a `.txt` target can hold CSV. For any other delimiter, call
`write_csv` directly. A field that contains the delimiter, a quote or a line
break is quoted. A quote, a line break, a letter, a digit, or one of `.`, `-`,
`+` and `:` (which numbers, dates and times hold) as the delimiter raises
`ValueError`, since no reader could split such a file back into fields.
In a one-column file an empty field is written as `""`, as pandas and Python's
`csv` module do: left bare it would be a blank line, which readers skip.

## Large files

Writing to a path streams: the rows go to disk in 64 KiB pieces as they are
produced, so a multi-gigabyte export needs no more memory than a small one.
A list of dicts is of course already in memory; pass a generator to keep
the input flat as well. A DataFrame that cannot go through Arrow is read
65,536 rows at a time, so it stays flat too.

```python
write_csv((row_to_dict(r) for r in cursor), "export.csv")
```

The rows go to a sibling temporary file that is renamed onto the target when
the write finishes. So if the write fails part-way — on a record with a key
the header does not have, say — whatever was at the path before is still
there, untouched, however far the write got. A reader never sees half a
file either: the rename is the moment the new export appears. The target
keeps its permissions across the replacement.

A few targets cannot be replaced this way and are written through directly:
a symlink, which a rename would overwrite instead of follow, a hard-linked
file, whose other links would keep the old content, a file you may not write,
which should raise rather than be replaced, a file owned by another user or
group, which would become yours, a file in a directory where you may not
create a file, which leaves no room for the temporary one, and a FIFO or a
device such as `/dev/stdout`, which have nothing to rename. For those a failure part-way
empties a regular file, since a truncated CSV reads as a complete export with
fewer rows, and leaves a FIFO or device alone: the error is raised, and the
rows it already received are not sent a second time. The name itself is never
removed, so a symlink stays a symlink and another user's file stays theirs.

A buffer such as `io.BytesIO` gets the whole file in one `write()` call, so
the output is held in memory before it is handed over.

## Excel on Windows and the byte order mark

A UTF-8 CSV without a BOM opens in Excel as the system code page, which turns
every non-ASCII character into mojibake. `bom=True` fixes it:

```python
write_csv(records, "out.csv", bom=True)      # "Café" stays "Café" in Excel
```

Off by default, so output stays byte-identical for anything that parses it.

## Selecting columns

```python
write_csv(records, "out.csv", columns=["sku", "name"])  # subset and order
write_csv(records, "out.csv", header=False)             # no header row
```

`header=False` does not make the write append. A path is always overwritten,
so appending means opening the file yourself:

```python
with open("out.csv", "ab") as fh:
    write_csv(more_records, fh, header=False)
```

`columns` works on every input type and stays zero-copy on the Arrow path, so
you no longer have to slice a DataFrame in Python first — which is what threw
away the speed this library is for. A name that is not in the data raises
`ValueError`: unlike the styling options this one decides the shape of the
file, so a silent drop would hand back something that looks complete. The
Excel writers take the same option; see
[Data sources](dataframes.md#selecting-columns).
