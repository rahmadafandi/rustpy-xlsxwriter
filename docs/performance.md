# Large files and performance

Run [`benchmarks/benchmark.py`](https://github.com/rahmadafandi/rustpy-xlsxwriter/blob/master/benchmarks/benchmark.py)
to reproduce these numbers on your own machine:

```bash
python benchmarks/benchmark.py               # the single-threaded table
python benchmarks/benchmark.py --concurrent  # 1M rows over 1/2/4/8 threads
```

## Single-threaded

| Output | Input type | Records | RustPy | Baseline | Speedup |
|---|---|---|---|---|---|
| **Excel** | Records (list of dicts) | 500K | ~2.99s | ~26.72s | **8.9x** |
| | | 1M | ~5.94s | ~51.92s | **8.7x** |
| | Pandas DataFrame | 500K | ~1.21s | ~9.11s | **7.6x** |
| | | 1M | ~2.41s | ~18.17s | **7.5x** |
| | Polars DataFrame | 500K | ~1.20s | ~8.59s | **7.1x** |
| | | 1M | ~2.42s | ~17.07s | **7.1x** |
| **CSV** | Records (generator) | 500K | ~0.16s | ~0.77s | **4.8x** |
| | | 1M | ~0.32s | ~1.53s | **4.8x** |
| | Pandas DataFrame | 1M | — | — | **~12x**† |
| | Polars DataFrame | 1M | — | — | (use Polars' native `write_csv`, already faster)† |

Baselines: Excel against Python `xlsxwriter`; records CSV against Python's
`csv` module; pandas DataFrame CSV against `DataFrame.to_csv()`.

!!! note "† DataFrame to CSV"

    Measured on a separate machine, so only the ratio is shown;
    `benchmarks/benchmark.py` does not reproduce it. The pandas
    path goes through the Arrow C Data Interface.

## Concurrency

Every row below writes **the same 1,000,000 records**, the Records row from the
table above, spread over more workers. `xlsxwriter` is measured at each worker
count too.

**Python 3.14, standard build**

| Workers | RustPy | xlsxwriter | Speedup |
|---|---|---|---|
| 1 | 8.88s | 65.40s | 7.4x |
| 2 | 6.56s | 72.79s | 11.1x |
| 4 | 5.79s | 168.62s | 29.1x |
| 8 | **5.26s** | 159.41s | **30.3x** |

**Python 3.14t, free-threaded**

| Workers | RustPy | xlsxwriter | Speedup |
|---|---|---|---|
| 1 | 9.00s | 71.54s | 7.9x |
| 2 | 4.61s | 43.07s | 9.3x |
| 4 | 2.63s | 27.67s | 10.5x |
| 8 | **1.63s** | 19.72s | **12.1x** |

In short: with the GIL, more threads still help RustPy (1.7x at eight
workers) because the save runs with the GIL released, while `xlsxwriter` gets
slower. On the free-threaded build both scale, and RustPy's lead grows to 12x.
Many concurrent exports favour 3.14t; one big export is a wash.

CSV from a DataFrame or Arrow table also runs with the GIL released, so
several such exports scale across threads on the standard build too.

??? note "Why the numbers scale the way they do"

    **With the GIL, RustPy still spreads.** It goes from 8.88s to 5.26s, a 1.7x
    gain, because the save (XML assembly and deflate, about two thirds of a write)
    runs with the GIL released. The rows are read through Python objects and stay
    serialised, which is why it is 1.7x and not 8x.

    `xlsxwriter` is pure Python throughout and gets *worse* past two workers, from
    65.40s to 159.41s. That is thread contention, not memory: free RAM never dropped
    below 7.9 GB during the run and swap stayed at zero.

    **Without the GIL both spread properly.** RustPy goes from 9.00s to 1.63s
    (**5.5x**) and `xlsxwriter` from 71.54s to 19.72s (**3.6x**). More of RustPy's
    work is Rust rather than interpreted bytecode, so its advantage widens from 7.9x
    at one worker to 12.1x at eight.

    A single write is about 1% slower on 3.14t, the usual price of the
    free-threaded interpreter. One big export is a wash; many concurrent exports
    favour the free-threaded build.

Measured on 8 physical cores (16 threads) and 16 GB, on a different machine
than the single-threaded table, so compare columns within a row, not across
the two tables.

Polars has no free-threaded wheel yet, so that input path is unavailable on
3.14t (pandas, Arrow and records all work).

## Where the speed comes from

1. **Arrow** for DataFrames: column buffers are read directly through the
   Arrow C Data Interface, for Excel and CSV. pandas `object` columns are
   converted by pyarrow first, which copies them; numeric columns are not.
2. **First-row type caching** for records: column types are detected once, not
   per cell.
3. **[Constant-memory mode](#constant-memory-mode)**: rows are flushed as
   they are written, so memory stays flat however long the sheet is.
4. **Formats built once** and reused across every cell.
5. **The GIL is released** for XML assembly and compression.
6. Release builds use LTO and a single codegen unit.

## Constant-memory mode

Every Excel sheet is written in constant-memory mode by default: each row is
flushed to the sheet XML as soon as it is written, strings go inline, and
nothing is buffered. Memory stays flat whether the sheet has a thousand rows or
a million. Images, textboxes, outline groups, cells on or above the header
row and plain `autofilter=True` all keep it.

A few options need to see or revisit rows after they are written, so they
take that one sheet out of constant-memory mode and buffer it in memory:

| Option | Why it buffers the sheet |
|---|---|
| [`dedupe_strings=True`](#string-deduplication) | every string is collected into the shared-string table |
| [`table=...`](guide/tables.md#excel-tables) | Excel stores the header and totals cells as part of the table, whose size is known only at the end |
| [`autofilter={...}`](guide/autofilter.md#filtering-rows) with filter conditions | deciding which rows to hide needs every row's values |
| [`cells={...}`](guide/formatting.md#single-cells) below the header row | the cell is written after the data |
| [`autofit=True`](guide/formatting.md#column-widths) | each column is sized from its widest value, so every row has to be seen |

Other sheets in the same workbook stay in constant-memory mode. `autofit` is
workbook-wide, so it buffers every sheet: for a very large export, set
`column_widths` instead.

## String deduplication

`dedupe_strings=True` stores each distinct string once in the workbook's
shared-string table instead of inline:

```python
from rustpy_xlsxwriter import FastExcel

events = [{"status": "open", "region": "North"} for _ in range(1000)]
raw_rows = [{"id": i} for i in range(1000)]

(
    FastExcel("dedupe.xlsx")
    .sheet("Events", events, dedupe_strings=True)  # lots of repeated text
    .sheet("Raw", raw_rows)                         # default: streamed
    .save()
)
```

The uncompressed XML shrinks a lot, but an `.xlsx` is a zip and deflate
already collapses repetition, so the on-disk win is modest and can even be
negative. Measured on 50k rows:

| Data | Uncompressed | On disk | Write time |
|---|---|---|---|
| Short repeats (4 distinct values) | -11% | **+2%** | 1.7x |
| Long repeats (20 distinct, 120 chars) | -56% | -5% | 1.1x |
| All-unique strings | +11% | -1% | 1.5x |
| 20 repeated text columns | -39% | -9% | 1.1x |

Worth enabling for sheets with many repeated long strings, or when the
consumer parses the uncompressed XML. Not worth it for short categorical
values. It buffers the sheet, so measure on your own data before turning it on
for a large export.

## Compression level

An `.xlsx` is a zip, and compressing the sheet XML is most of what saving
costs: on a multi-sheet workbook, 59% of the whole write. `compression_level`
sets it, 1 to 9, default 6:

```python
FastExcel("fast.xlsx", compression_level=3).sheet("Raw", raw_rows).save()
```

Measured on four sheets of 200k rows x 5 columns:

| Level | Write time | On disk | Speedup |
|---|---|---|---|
| 1 | 1.34s | 32.2 MB | **1.75x** |
| 3 | 1.63s | 20.7 MB | **1.44x** |
| 6 (default) | 2.35s | 18.9 MB | 1.00x |
| 9 | 5.99s | 18.8 MB | 0.39x |

- `3` is the one to reach for: a third off the write for 9% more file.
- `1` pays 70% more disk for half the time, worth it for a temporary file or
  something about to be re-compressed in transit.
- `9` is never worth it: two and a half times the write time to save 0.5% of
  the file.

A level outside 1 to 9 raises `ValueError` rather than silently falling back
to the default.

## Very large workbooks

Every workbook is written as ZIP64, so the 4 GB limit of a plain zip entry
(around 150 million cells, a million rows across 185 columns) does not apply.
There is nothing to switch on, and the cost is a flat 432 bytes per file.

Excel's own limits still apply, and raise `ValueError`: 1,048,576 rows and
16,384 columns per sheet, and 32,767 characters per cell. A string past that
limit in `cells`, a note, a merge value, a header or `totals_label` is refused
before any row is written, and the error names where it is.

??? note "Why ZIP64 is always on"

    Whether a sheet needs ZIP64 cannot be decided once the limit is hit: a
    sheet's final size is unknown until it has been written, and the zip is
    streamed, so the header has to say ZIP64 from the start.

## Replacing an existing file

A workbook written to a path goes to a temporary file beside it, which is
flushed to disk and renamed onto the path once the zip is complete, and the
directory is synced after the rename, so a crash
soon after `save()` returns cannot leave an empty file. If the write fails
part-way, on a full disk say, the file that was there before is still there, and no
temporary file is left behind. A mistake in the data, such as a table name
used twice, is caught before anything is written at all. An `OSError` from
writing the path carries it as `filename`.

??? note "Targets written in place"

    The replacement keeps the old file's permissions. A symlink to a regular
    file stays a link: the file it points to is replaced the same way, beside
    itself, so a failed write keeps its old content. A FIFO, a hard-linked file, a file you may not
    write and one owned by another user or group are written through
    directly: a rename would leave the other links on the old content, replace
    a read-only file that should raise `PermissionError`, and hand someone
    else's file to you.

CSV follows the same approach; see [CSV and TSV](guide/csv.md#large-files).
