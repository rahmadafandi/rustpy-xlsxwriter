# Data types and edge cases

How each Python and DataFrame value lands in a cell, and the cases where Excel
cannot hold what you passed. The rule throughout: a value that would be
written wrong raises or warns, instead of producing a file that looks right
and is not.

| Value | xlsx | CSV |
|---|---|---|
| `None`, NaN, `pd.NA`, `pd.NaT` | empty cell, or [`na_rep`](#missing-values-nan-and-infinity) | empty field, or `na_rep` |
| `inf`, `-inf` | empty cell, or [`inf_value`](#missing-values-nan-and-infinity) | empty field, or `inf_value` |
| integer past 2^53 | [text](#whole-numbers-above-253), with a warning | exact digits |
| `Decimal` | [nearest float](#decimals) | exact digits |
| aware `datetime` | [wall-clock time](#dates-times-and-timezones), offset dropped | with offset |
| date before 1900 | `ValueError` | as is |
| `timedelta`, `bytes`, complex | [`ValueError`](#column-types-a-dataframe-can-hold) | `ValueError` |
| list, tuple, dict, set, numpy array | [`ValueError`](#column-types-a-dataframe-can-hold) | `ValueError` |
| text over 32,767 characters | [`ValueError`](../performance.md#very-large-workbooks) | as is |

## Records must carry the same keys

The header comes from the first record, because a generator gives no way to
look ahead. Later records are matched to it by key name, so keys may arrive in
any order:

```python
from rustpy_xlsxwriter import FastExcel

rows = [
    {"id": 1, "name": "Alice"},
    {"name": "Bob", "id": 2},   # lands under the right headers
    {"id": 3},                  # missing "name": the cell is left empty
]
FastExcel("keys.xlsx").sheet("S", rows).save()
```

The examples below reuse the imports above.

A record carrying a key the first one did not have raises, because the header
row has already been written:

```text
FastExcel("out.xlsx").sheet("S", [{"a": 1}, {"a": 2, "b": 3}]).save()
# ValueError: record 1: no column 'b'. The header comes from the first record (a) ...
```

Normalise the records first, or hand over a DataFrame, which carries its own
schema.

An item that is not a dict raises `TypeError` naming it, for CSV and xlsx
alike (`record 1: items in records must be dictionaries, not int`), and a
record that changes size while it is written raises `RuntimeError`. In
`write_worksheets` a value error also names the sheet:
`sheet 'S2', record 0, key 'b': ...`.

## Missing values, NaN and infinity

Excel has no cell type for NaN or infinity, so both are written as an empty
cell by default, which makes missing data indistinguishable from a blank. Name
a representation to keep them apart:

```python
from rustpy_xlsxwriter import write_csv

data = [{"x": 1.5}, {"x": float("nan")}, {"x": float("inf")}]

FastExcel("missing.xlsx").format(na_rep="N/A", inf_value="INF").sheet("S", data).save()
write_csv(data, "missing.csv", na_rep="N/A", inf_value="INF")
```

- `na_rep` covers `None`, `pd.NA`, `pd.NaT`, an Arrow null, a float NaN and a
  key a record leaves out, as one setting. pandas turns NaN in a float column
  into an Arrow null, so a setting that caught only true NaN would do nothing
  on the most common input.
- `inf_value` is separate, since infinity is a value, not a missing one.
  `-inf` takes the same text with a leading `-`, matching Excel's own
  `INF`/`-INF`.
- In xlsx, an `na_rep` or `inf_value` longer than a cell holds (32,767
  characters, counting the `-` of `-inf`) raises `ValueError` before anything
  is written.

## Whole numbers above 2^53

Excel stores every number as a 64-bit float, which holds each integer only up
to 9,007,199,254,740,992 (2^53). An integer past that, either sign, is written
to xlsx as text, so its digits survive, with one warning per column:

```python
from rustpy_xlsxwriter import write_worksheet

write_worksheet([{"id": 9007199254740993}], "big.xlsx")
# UserWarning: sheet 'Sheet1', column 'id': 1 integer beyond 2^53 written as text, ...
```

This covers Python ints of any size, numpy integers, and 64-bit DataFrame
columns. CSV is text already and writes every integer's exact digits.

!!! tip "Identifiers belong in a text column"

    Excel shows only 15 significant digits, so a 16-digit number below 2^53,
    such as a national ID, is exact in the file but displays with a trailing
    zero, and saving it again from Excel keeps the rounded value. Pass IDs as
    strings, which also keeps any leading zeros:
    `write_worksheet([{"id": str(3201234567890123)}], "ids.xlsx")`.

## Decimals

Excel has no decimal type. A Python `Decimal`, and a decimal column in a
DataFrame, are written to xlsx as the nearest float: trailing zeros go, and so
does every digit past the 15th or 16th significant one.

```python
from decimal import Decimal

from rustpy_xlsxwriter import Format

write_worksheet(
    [{"price": Decimal("1.10")}],
    "prices.xlsx",
    column_formats={"price": Format().set_num_format("0.00")},  # shows 1.10
)
write_csv([{"price": Decimal("1.10")}], "prices.csv")           # writes 1.10
```

For money that is usually fine, provided the cell is formatted to show the
cents. When the exact digits matter in xlsx, pass `str(value)`.

CSV is text, so nothing is lost there: a `Decimal` is written as its own text,
which `Decimal(text)` reads back exactly. A `Decimal` NaN or infinity takes
`na_rep` and `inf_value`, as a float does.

??? note "Decimal columns in a DataFrame"

    A DataFrame decimal column (an Arrow `decimal128`, say) is written to CSV
    with as many fractional digits as its scale, so `2.5` at scale 2 becomes
    `2.50`. A pandas object column of `Decimal` values keeps each value's own
    text instead, as a list of dicts does: `[Decimal("1.10"),
    Decimal("2.5"), Decimal("1E+2")]` is written `1.10`, `2.5` and `1E+2`.

## Dates, times and timezones

Dates and datetimes are written as Excel dates, formatted with
`datetime_format` (default `yyyy-mm-ddThh:mm:ss`). A `datetime.time` is
written as an Excel time, formatted `hh:mm:ss`, so it can be summed and
compared like any time; CSV writes `HH:MM:SS`. A `column_formats` entry
overrides either format.

**Timezones** survive in CSV and not in xlsx, which has no timezone. In xlsx
an aware datetime is written as its own local wall clock, and the offset is
dropped:

| Value | xlsx | CSV |
|---|---|---|
| naive `datetime` | as given | as given, no offset |
| aware Python `datetime` | its wall-clock time | wall-clock time and offset, as `isoformat()` writes it |
| aware DataFrame column | its wall-clock time in the column's zone | the UTC time with `+00:00` |
| aware `datetime` in a pandas `object` column | its own wall-clock time | the UTC time with `+00:00` |

So a polars column converted with `dt.convert_time_zone("Asia/Jakarta")`,
which shows 19:00, is written to xlsx as 19:00, the same value
`dt.replace_time_zone(None)` gives. The frame you passed is not modified.

The wall clock drops the instant: `12:00+00:00` and `12:00+07:00` both become
12:00 in xlsx. To line values up across zones, convert them to one zone first:

=== "Records"

    ```python
    from datetime import datetime, timezone, timedelta

    events = [{"at": datetime(2026, 1, 1, 12, tzinfo=timezone(timedelta(hours=7)))}]
    events = [{**r, "at": r["at"].astimezone(timezone.utc)} for r in events]
    write_worksheet(events, "utc.xlsx")
    ```

=== "polars"

    ```python
    import polars as pl
    from datetime import datetime

    df = pl.DataFrame({"at": [datetime(2026, 1, 1, 12)]}).with_columns(
        pl.col("at").dt.replace_time_zone("Asia/Jakarta")
    )
    df = df.with_columns(pl.col("at").dt.convert_time_zone("UTC"))
    write_worksheet(df, "utc.xlsx")
    ```

=== "pandas"

    ```python
    import pandas as pd

    df = pd.DataFrame({"at": pd.to_datetime(["2026-01-01 12:00"]).tz_localize("Asia/Jakarta")})
    df["at"] = df["at"].dt.tz_convert("UTC")
    write_worksheet(df, "utc.xlsx")
    ```

An Arrow stream that is not a polars or pandas DataFrame, such as a pyarrow
`Table`, cannot be converted for you: an aware column there raises
`ValueError` naming the column and its zone. Drop the zone first with
`pyarrow.compute.local_timestamp`, or pass a DataFrame.

**Dates before 1900** cannot be stored in xlsx: Excel's calendar runs from
1900-01-01 to 9999-12-31, and a date outside it raises `ValueError` naming the
value and where it came from (`... is outside Excel's calendar (1900-01-01 to
9999-12-31)`). Write such a column as text to keep it. CSV has no calendar
floor and writes them as they are; its own limit is the years 0 to 9999, and
the error says so (`... is outside the years 0 to 9999`). A numpy
`datetime64` inside a record goes through a Python `datetime`, so there the
limit is the years 1 to 9999.

??? note "Fractions of a second"

    Excel stores a datetime as a day count with the time as the fraction,
    which holds about a microsecond; its number formats show at most
    milliseconds, so ask for them with `hh:mm:ss.000`. CSV writes `.ffffff`,
    the way `isoformat()` does, and nanoseconds as `.fffffffff`: from an
    Arrow column, from a pandas `Timestamp` (also on the column-by-column
    path), and from a numpy `datetime64[ns]` in a record when pandas is
    installed. A plain Python `datetime` holds microseconds only.

??? note "Years outside 0 to 9999, `Timestamp` and `datetime64`"

    - CSV refuses a year outside 0 to 9999, which an ISO-8601 date has no
      digits for. polars can hold one, and so can a pandas column with a
      non-nanosecond unit. That raises `ValueError` naming the column (or the
      record and key) and the date.
    - A pandas `Timestamp` outside the years 0 to 9999 raises the same way,
      for xlsx and CSV, from a list of dicts, an object column or a category
      column with object categories. A `Timestamp` in year 0 is written to
      CSV, as a `datetime64` column's year 0 is.
    - A numpy `datetime64` in a list of records is written as a datetime; one
      outside the years 1 to 9999 raises `ValueError`. One with a unit
      multiplier, such as `datetime64[10ms]`, in an object column is written
      correctly; such a frame is written column by column.
    - An aware pandas `category` or dictionary-encoded `ArrowDtype` column of
      datetimes follows the DataFrame row of the timezone table.

## Column types a DataFrame can hold

A DataFrame column whose type has no cell to go in raises `ValueError` naming
the column, instead of writing it empty:

| Column type | Written as |
|---|---|
| pandas `category`, polars `Categorical` and `Enum` | their values |
| time of day | an Excel time / `HH:MM:SS` |
| decimal | the nearest float in xlsx, the exact digits in CSV |
| an all-null column | empty cells |
| `arrow.json` extension | its text |
| duration (`timedelta`) | `ValueError`: cast it to a string, or to a number of seconds |
| pandas `Period` | `ValueError`: `.dt.to_timestamp()` for a date, `.astype(str)` for text |
| binary, list, struct, other extension types, and anything else | `ValueError` |

A duration is refused rather than guessed, because a guess at the unit would
be silently wrong. An extension type's stored values are an encoding, so one
the writer does not know is refused.

??? note "Frames written column by column, and lists of records"

    - The same columns are refused when a frame cannot go through Arrow
      (pyarrow is not installed, or an `object` column mixes types) and is
      written column by column instead, to xlsx and CSV alike. That covers a
      value that is a list, tuple, dict, set or numpy array.
    - A list of records follows the same rules: a `timedelta` (pandas
      `Timedelta` and numpy `timedelta64` included), `bytes`, complex, list,
      tuple, dict, set or numpy array value raises the same `ValueError`,
      naming the record and key.
    - A list of records holding `Period` objects writes them as text.
