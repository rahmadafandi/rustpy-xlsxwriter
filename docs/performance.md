# Performance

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

*Baselines: Excel → Python `xlsxwriter`; Records CSV → Python `csv` module; Pandas DataFrame CSV → `DataFrame.to_csv()`.*

† *DataFrame → CSV measured on a separate machine, so only the ratio is shown.
The Pandas path goes through the zero-copy Arrow C Data Interface.*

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
than the single-threaded table, so compare columns within a row, not across the
two tables.

Polars has no free-threaded wheel yet, so that input path is unavailable on
3.14t (pandas, Arrow and records all work).

## Where the speed comes from

1. **Arrow zero-copy** for DataFrames: column buffers are read directly through
   the Arrow C Data Interface, for Excel and CSV.
2. **First-row type caching** for records: column types are detected once, not
   per cell.
3. **Constant-memory mode**: rows are flushed as they are written, so memory
   stays flat however long the sheet is.
4. **Formats built once** and reused across every cell.
5. **The GIL is released** for XML assembly and compression.
6. Release builds use LTO and a single codegen unit.

For the biggest files, see [Very large workbooks](guide/dataframes.md#very-large-workbooks)
and [Compression level](guide/dataframes.md#compression-level).
