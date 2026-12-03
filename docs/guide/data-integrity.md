# Data integrity

## Data Validation

```python
write_worksheet(
    rows,
    "out.xlsx",
    data_validations={
        "status": {"type": "list", "values": ["open", "closed", "blocked"],
                   "input_message": "Pick one"},
        "qty":    {"type": "whole_number", "criteria": ">=", "value": 0,
                   "error_message": "Quantity cannot be negative"},
        "score":  {"type": "decimal", "criteria": "between", "min": 0, "max": 100},
    },
)
```

Types: `list` (the dropdown), `whole_number`, `decimal`, `text_length`,
`custom`, `any`. Every rule also takes `input_title`, `input_message`,
`error_title`, `error_message`, `error_style` (`stop`, `warning`,
`information`), `ignore_blank` and `show_dropdown`.

Rules cover the column's data rows, never the header. Two limits Excel
imposes are raised rather than written into a file it would refuse to open: an
inline `list` is capped at 255 characters including separators, and a fraction
given to `whole_number` or `text_length` is rejected instead of truncated.
So are values that would be written wrong: one outside a 32-bit integer for
`whole_number` (or negative for `text_length`), NaN or infinity, a bool where a
number goes, an empty `list`, and a `list` value with a comma, which Excel would
split into two items. A `min` above `max` raises too, since no entry would
pass. A `min` or `max` without `between` or `not_between`, or a
`value` with them, raises rather than being ignored.

## Records must carry the same keys

The header comes from the first record, because a generator gives no way to
look ahead. Later records are matched to it **by key name**, so one whose keys
arrive in another order still lands in the right columns:

```python
rows = [{"id": 1, "name": "Alice"}, {"name": "Bob", "id": 2}]
# Bob stays under "name", 2 stays under "id".
```

A record missing a key leaves that cell empty. A record carrying a key the
first one did not have raises, because the header row has already been written
and a column cannot be given a title after the fact:

```python
FastExcel("out.xlsx").sheet("S", [{"a": 1}, {"a": 2, "b": 3}]).save()
# ValueError: record 1: no column 'b'. The header comes from the first record (a) …
```

Normalise the records first, or hand over a DataFrame, which carries its own
schema and has no first-record problem.

## Whole numbers above 2^53

Excel stores every number as a 64-bit float, which holds each integer only up
to 9,007,199,254,740,992 (2^53). An integer past that, either sign, is written
to xlsx as text, so its digits survive, with one warning per column:

```python
write_worksheet([{"id": 9007199254740993}], "out.xlsx")
# UserWarning: sheet 'Sheet1', column 'id': 1 integer beyond 2^53 written as text, …
# the cell holds the text 9007199254740993
```

This covers Python ints of any size, numpy integers, and 64-bit DataFrame
columns. CSV is text already and writes every integer's exact digits.

Excel itself shows only 15 significant digits, so a 16-digit number below 2^53,
such as a national ID, is exact in the file but displays with a trailing zero,
and saving it again from Excel keeps the rounded value. Identifiers like these
belong in a text column, where they also keep any leading zeros:

```python
write_worksheet([{"id": str(3201234567890123)}], "out.xlsx")
```

## Decimals: exact in CSV, floats in xlsx

Excel has no decimal type: every number is a 64-bit float. A Python `Decimal`,
and a decimal column in a DataFrame, are written to xlsx as the nearest float.
Trailing zeros go, and so does every digit past the 15th or 16th significant
one:

```python
write_worksheet([{"price": Decimal("1.10")}], "out.xlsx")   # cell holds 1.1
```

For money that is usually fine, provided the cell is formatted to show the
cents: `column_formats={"price": Format().set_num_format("0.00")}`. When the
exact digits matter in xlsx, pass the text instead: `str(value)`.

CSV is text, so nothing has to be lost there. A `Decimal` is written as its
own text, which `Decimal(text)` reads back exactly, trailing zeros and
exponent included. A DataFrame decimal column is written with as many
fractional digits as its scale. That includes a pandas object column of
`Decimal` values, which pyarrow gives the largest scale among them:
`[Decimal("1.10"), Decimal("2.5"), Decimal("1E+2")]` is written `1.10`,
`2.50` and `100.00`, and `-0.00` loses its sign. Pass a list of dicts for each value's own
text:

```python
write_csv([{"price": Decimal("1.10")}], "out.csv")            # price\n1.10
write_csv([{"n": Decimal("12345678901234567890.12")}], "out.csv")
# n\n12345678901234567890.12
```

A `Decimal` NaN or infinity takes `na_rep` and `inf_value`, as a float does.
Before 0.9 CSV got the nearest float too, so `1.10` came out as `1.1`; a
pipeline that compared the text will see the trailing zeros now.

## Dates, times and timezones

**Fractions of a second** are kept. Excel stores a datetime as a day count
with the time as the fraction, which holds about a microsecond; its number
formats show at most milliseconds, so ask for them with `hh:mm:ss.000`. CSV
writes `.ffffff`, the way `isoformat()` does, and nanoseconds from an Arrow
column as `.fffffffff`. A frame written column by column instead (pyarrow is
not installed, or an `object` column mixes types) passes through Python
`datetime`s, which hold microseconds, so the last three digits are dropped
there: `.123456789` becomes `.123456`.

**A `datetime.time`** is written as an Excel time, formatted `hh:mm:ss`,
so it can be formatted, summed and compared like any time. CSV writes
`HH:MM:SS`. A `column_formats` entry overrides the time format.

**Timezones** survive in CSV and not in xlsx, which has no timezone. The xlsx
rule is one sentence: an aware datetime is written as its **own local wall
clock**, and the offset is dropped.

| Value | xlsx | CSV |
|---|---|---|
| naive `datetime` | as given | as given, no offset |
| aware Python `datetime` | its wall-clock time | wall-clock time and offset, as `isoformat()` writes it |
| aware DataFrame column, including a pandas `category` or dictionary-encoded `ArrowDtype` of datetimes | its wall-clock time in the column's zone | the UTC time with `+00:00` |
| aware `datetime` in a pandas `object` column | its own wall-clock time | the UTC time with `+00:00`, as for any DataFrame column |

So a polars column converted with `dt.convert_time_zone("Asia/Jakarta")`,
which shows 19:00, is written to xlsx as 19:00, the same value polars'
`dt.replace_time_zone(None)` and pandas' `dt.tz_localize(None)` give. A
DataFrame is converted that way automatically, column by column, using the
library's own timezone database; the frame you passed is not modified. In a
pandas object column of aware `datetime` values, each value keeps its own
wall clock, as it would in a list of dicts.

The wall clock drops the instant: `12:00+00:00` and `12:00+07:00` both become
12:00 in xlsx. To line values up across zones, convert them to one zone
first:

```python
rows = [{**r, "at": r["at"].astimezone(timezone.utc)} for r in rows]
df = df.with_columns(pl.col("at").dt.convert_time_zone("UTC"))      # polars
df["at"] = df["at"].dt.tz_convert("UTC")                             # pandas
```

An Arrow stream that is not a polars or pandas DataFrame, such as a pyarrow
`Table`, cannot be converted for you; an aware column there, dictionary-encoded
or not, raises `ValueError` naming the column and its zone. Drop the zone first with
`pyarrow.compute.local_timestamp`, or pass a DataFrame.

Before 0.9 a DataFrame's aware column was written as its UTC time, out of
step with both libraries and with a list of dicts. CSV keeps the instant in
every case, and `datetime.fromisoformat` reads back the value you wrote.

**Dates before 1900** cannot be stored in xlsx; Excel's calendar starts on
1900-01-01 and ends on 9999-12-31. A date outside it raises `ValueError`, from
a list of dicts and from a DataFrame alike, naming the value and where it came
from:

```
record 41, key 'born': 1850-01-01 is outside Excel's calendar (1900-01-01 to 9999-12-31), …
column 'born': 1850-01-01 is outside Excel's calendar (1900-01-01 to 9999-12-31), …
```

Earlier versions wrote such a DataFrame cell empty without an error. To keep
old dates in xlsx, write the column as text. CSV
has no calendar floor and writes them as they are. The one date CSV refuses is
a year outside 0 to 9999, which an ISO-8601 date has no digits for: polars can
hold one, and so can a pandas column with a non-nanosecond unit. That raises
`ValueError` naming the column (or the record and key) and the date.

A pandas `Timestamp` outside the years 0 to 9999 raises the same way, for xlsx
and CSV, from a list of dicts, an object column or a category column with
object categories. pyarrow converts it from a placeholder year, so earlier
versions wrote it as 1971 or 1972 without an error. A `Timestamp` in year 0 is
written to CSV, as a `datetime64` column's year 0 is; earlier versions refused
it on some paths and wrote it on others. A numpy `datetime64` with a unit
multiplier, such as `datetime64[10ms]`, in an object column is written
correctly too: pyarrow ignores the multiplier, so earlier versions wrote 2024
as 1975, and such a frame is now written column by column instead.

## Column types a DataFrame can hold

A DataFrame column whose type has no cell to go in raises `ValueError`
naming the column, instead of writing it empty:

| Column type | Written as |
|---|---|
| pandas `category`, polars `Categorical` and `Enum` | their values |
| time of day | an Excel time / `HH:MM:SS` |
| decimal | the nearest float in xlsx, the exact digits in CSV |
| an all-null column | empty cells |
| duration (`timedelta`) | `ValueError`: cast it to a string, or to a number of seconds |
| pandas `Period` | `ValueError`: `.dt.to_timestamp()` for a date, `.astype(str)` for text |
| binary, list, struct, and anything else | `ValueError` |

Earlier versions wrote all of these, categories and times included, as empty
cells and reported success. A duration is refused rather than guessed, because
a guess at the unit would be silently wrong.

The same columns are refused when a frame cannot go through Arrow (pyarrow
is not installed, or an `object` column mixes types) and is written column by
column instead, to xlsx and to CSV alike. That covers a value that is a list,
tuple, dict, set or numpy array. There, earlier versions wrote such a value,
an `Interval` or a `Period` as its `str()`, and an all-`NaT` duration column
as empty cells; CSV did so up to 0.9.2.

A list of records follows the same rules: a `timedelta` (pandas `Timedelta`
and numpy `timedelta64` included), `bytes` or complex value raises the same
`ValueError`, naming the record and key, where earlier versions wrote its
`str()`, or for a numpy complex only its real part. A numpy `datetime64` is
written as a datetime rather than as text, and one outside the years 1 to
9999 raises `ValueError`; a year past about 292,000 used to wrap round to a
date in range. One in nanoseconds, the unit pandas
uses, was written as its raw count, such as `1.7e18`, as was a nanosecond
`timedelta64` instead of being refused.

A pandas `Period` was worse: it was written as a number, the count of periods
since 1970, so January 2026 came out as `672`. It travels as an Arrow extension
type whose stored values are that count, and the same goes for any extension
type: the stored values are an encoding, so an extension the writer does not
know is refused. `arrow.json` is written as its text. A list of records holding
`Period` objects was never affected and writes them as text.

## Missing values, NaN and infinity

Excel has no cell type for `NaN` or `inf`, so both are written as an **empty
cell**. That is the default, and it means a column of missing data is
indistinguishable from a column of blanks. Name a representation to keep them
apart:

```python
FastExcel("out.xlsx").format(na_rep="N/A", inf_value="INF").sheet("S", df).save()

write_csv(df, "out.csv", na_rep="N/A", inf_value="INF")
```

`na_rep` covers `None`, `pd.NA`, `pd.NaT`, an Arrow null, a float `NaN` and a key a record leaves out as one setting, on
purpose: pandas turns `NaN` in a float column into an Arrow null, so a knob
that caught only true `NaN` would do nothing on the most common input there is.
`inf_value` is separate — infinity is a value, not a missing one — and `-inf`
takes the same text with a leading `-`, matching Excel's own `INF`/`-INF`.

CSV carries no formatting, so every Excel-only option is dropped —
`float_format`, `column_formats`, `header_format`, freeze panes, merges,
banding, row heights and formats, `password`, `dedupe_strings`. Only
`delimiter`, `sanitize_formulas`, `bom`, `columns`, `header`, `na_rep` and
`inf_value` apply. Switching a target from `.xlsx` to
`.csv` therefore silently changes the output, so the builder warns and names
what it discarded:

```python
FastExcel("out.csv").format(float_format="0.00").sheet("S", rows).save()
# UserWarning: CSV/TSV output ignores Excel-only options: float_format. …
```

The data is still written correctly — only the styling is gone.
