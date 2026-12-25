"""Arrow column types beyond the plain scalars.

The Arrow path used to write any type it had no accessor for as empty cells,
and report success. A pandas `category` column, a polars `Enum`, a time, a
decimal, a list: the file came back with the column blank and nothing said so.

Now each type either arrives with its value or raises a `ValueError` naming
the column. Every case runs through both writers and, where the library can
produce the type, through both polars and pandas, since they hand over
different Arrow types for the same data (string views vs large strings,
different dictionary key widths, `time64[ns]` vs `time64[us]`).
"""

import datetime as dt
import decimal
import io

import numpy as np
import openpyxl
import pytest
from conftest import csv_lines, pl

from rustpy_xlsxwriter import write_csv, write_worksheet

pd = pytest.importorskip("pandas")
pytest.importorskip("pyarrow")

T1 = dt.time(13, 30)
T2 = dt.time(1, 2, 3, 500000)
D1 = decimal.Decimal("1.10")
D2 = decimal.Decimal("-2.25")


def _cells(tmp_path, df, **kwargs):
    path = tmp_path / "out.xlsx"
    write_worksheet(df, str(path), **kwargs)
    ws = openpyxl.load_workbook(path).active
    return [[c for c in row] for row in ws.iter_rows(min_row=2)]


def _values(tmp_path, df, **kwargs):
    return [[c.value for c in row] for row in _cells(tmp_path, df, **kwargs)]


# label -> (frame factory, values Excel should hold, CSV lines after the header)
SUPPORTED = {
    "polars-categorical": (
        lambda: pl.DataFrame({"v": pl.Series(["open", "closed"], dtype=pl.Categorical)}),
        ["open", "closed"],
        ["open", "closed"],
    ),
    "polars-enum": (
        lambda: pl.DataFrame({"v": pl.Series(["b", "a"], dtype=pl.Enum(["a", "b"]))}),
        ["b", "a"],
        ["b", "a"],
    ),
    "pandas-category": (
        lambda: pd.DataFrame({"v": pd.Categorical(["open", "closed"])}),
        ["open", "closed"],
        ["open", "closed"],
    ),
    "pandas-category-int": (
        lambda: pd.DataFrame({"v": pd.Categorical([10, 20])}),
        [10, 20],
        ["10", "20"],
    ),
    "polars-time": (
        lambda: pl.DataFrame({"v": [T1, T2]}),
        [T1, T2],
        ["13:30:00", "01:02:03.500000"],
    ),
    "pandas-time": (
        lambda: pd.DataFrame({"v": [T1, T2]}),
        [T1, T2],
        ["13:30:00", "01:02:03.500000"],
    ),
    "polars-decimal": (
        lambda: pl.DataFrame({"v": [D1, D2]}),
        [1.1, -2.25],
        ["1.10", "-2.25"],
    ),
    "pandas-decimal": (
        lambda: pd.DataFrame({"v": [D1, D2]}),
        [1.1, -2.25],
        ["1.10", "-2.25"],
    ),
}


@pytest.mark.parametrize("label", sorted(SUPPORTED))
def test_excel_writes_the_value(tmp_path, label):
    make, expected, _ = SUPPORTED[label]
    assert [row[0] for row in _values(tmp_path, make())] == expected


@pytest.mark.parametrize("label", sorted(SUPPORTED))
def test_csv_writes_the_value(label):
    make, _, expected = SUPPORTED[label]
    assert csv_lines(make()) == ["v", *expected]


def _pa_frame(arrow_type, values):
    """A pandas frame backed by an exact Arrow type, for the types neither
    library produces from plain Python values."""
    import pyarrow as pa

    return pa.table({"v": pa.array(values, type=arrow_type)}).to_pandas(types_mapper=pd.ArrowDtype)


@pytest.mark.parametrize(
    "unit, values, csv",
    [
        ("s", [T1], "13:30:00"),
        ("ms", [dt.time(1, 2, 3, 250000)], "01:02:03.250000"),
        ("us", [T2], "01:02:03.500000"),
        ("ns", [T2], "01:02:03.500000"),
    ],
)
def test_every_time_unit(tmp_path, unit, values, csv):
    import pyarrow as pa

    arrow_type = pa.time32(unit) if unit in ("s", "ms") else pa.time64(unit)
    df = _pa_frame(arrow_type, values)
    assert _values(tmp_path, df) == [values]
    assert csv_lines(df) == ["v", csv]


def test_sub_microsecond_time_keeps_its_digits_in_csv():
    import pyarrow as pa

    table = pa.table({"v": pa.array([3_723_000_000_001], type=pa.time64("ns"))})
    assert csv_lines(table.to_pandas(types_mapper=pd.ArrowDtype)) == ["v", "01:02:03.000000001"]


@pytest.mark.parametrize("width", [32, 64, 128, 256])
def test_every_decimal_width(tmp_path, width):
    import pyarrow as pa

    make = getattr(pa, f"decimal{width}")
    df = _pa_frame(make(9, 2), [D1, D2])
    assert _values(tmp_path, df) == [[1.1], [-2.25]]
    assert csv_lines(df) == ["v", "1.10", "-2.25"]


def test_decimal_is_correctly_rounded_past_two_to_the_53(tmp_path):
    # The unscaled integer is past 2^53, so converting it to f64 and then
    # dividing by 10^4 rounds twice and lands one ulp off (…222.791).
    value = decimal.Decimal("14495820535222.7900")
    df = pl.DataFrame({"v": [value]})
    assert _values(tmp_path, df) == [[float(value)]]
    # CSV carries the exact digits, with no float in between.
    assert csv_lines(df) == ["v", "14495820535222.7900"]


def test_time_cells_carry_a_time_format(tmp_path):
    cell = _cells(tmp_path, pl.DataFrame({"v": [T1]}))[0][0]
    assert cell.number_format == "hh:mm:ss"


def test_column_format_overrides_the_time_format(tmp_path):
    from rustpy_xlsxwriter import Format

    fmt = Format().set_num_format("hh:mm:ss.000")
    cell = _cells(tmp_path, pl.DataFrame({"v": [T2]}), column_formats={"v": fmt})[0][0]
    assert cell.number_format == "hh:mm:ss.000"
    assert cell.value == T2


def test_banded_time_keeps_its_format(tmp_path):
    rows = _cells(tmp_path, pl.DataFrame({"v": [T1, T2, T1]}), banded_rows="#EEEEEE")
    assert [r[0].number_format for r in rows] == ["hh:mm:ss"] * 3
    assert [r[0].value for r in rows] == [T1, T2, T1]


@pytest.mark.parametrize("zero_d", [False, True], ids=["scalar", "0-d-array"])
def test_records_write_an_ns_datetime64_as_a_datetime(tmp_path, zero_d):
    """numpy gives the ns unit a __float__, so it was written as 1.7e18."""
    np = pytest.importorskip("numpy")
    value = np.datetime64("2024-01-02T03:04:05", "ns")
    if zero_d:
        value = np.array(value)
    rows = [{"a": value}]
    assert _values(tmp_path, rows) == [[dt.datetime(2024, 1, 2, 3, 4, 5)]]
    assert csv_lines(rows) == ["a", "2024-01-02T03:04:05"]


@pytest.mark.parametrize(
    "make",
    [
        lambda: pl.DataFrame({"v": pl.Series(["a", None], dtype=pl.Categorical)}),
        lambda: pd.DataFrame({"v": pd.Categorical(["a", None])}),
    ],
    ids=["polars", "pandas"],
)
def test_null_in_a_categorical_takes_na_rep(tmp_path, make):
    assert _values(tmp_path, make(), na_rep="-") == [["a"], ["-"]]
    assert csv_lines(make(), na_rep="-") == ["v", "a", "-"]


def test_all_null_categorical_with_an_empty_dictionary(tmp_path):
    df = pl.DataFrame({"v": pl.Series([None, None], dtype=pl.Categorical)})
    assert _values(tmp_path, df, na_rep="-") == [["-"], ["-"]]
    assert csv_lines(df, na_rep="-") == ["v", "-", "-"]


def test_categorical_supplies_url_display_text(tmp_path):
    df = pl.DataFrame(
        {
            "link": ["https://example.com"],
            "label": pl.Series(["Example"], dtype=pl.Categorical),
        }
    )
    path = tmp_path / "out.xlsx"
    write_worksheet(df, str(path), url_columns={"link": "label"})
    cell = openpyxl.load_workbook(path).active.cell(2, 1)
    assert cell.value == "Example"
    assert cell.hyperlink.target == "https://example.com"


# label -> (frame factory, a word the message must contain)
UNSUPPORTED = {
    "polars-duration": (lambda: pl.DataFrame({"v": [dt.timedelta(seconds=5)]}), "duration"),
    "pandas-duration": (lambda: pd.DataFrame({"v": pd.to_timedelta([5], unit="s")}), "duration"),
    "polars-binary": (lambda: pl.DataFrame({"v": [b"x"]}), "Binary"),
    "pandas-binary": (lambda: pd.DataFrame({"v": [b"x"]}), "Binary"),
    "polars-list": (lambda: pl.DataFrame({"v": [[1, 2]]}), "List"),
    "polars-struct": (lambda: pl.DataFrame({"v": [{"a": 1}]}), "Struct"),
}


@pytest.mark.parametrize("label", sorted(UNSUPPORTED))
def test_excel_refuses_and_names_the_column(tmp_path, label):
    make, word = UNSUPPORTED[label]
    with pytest.raises(ValueError, match=f"column 'v'.*{word}"):
        write_worksheet(make(), str(tmp_path / "out.xlsx"))


@pytest.mark.parametrize("label", sorted(UNSUPPORTED))
def test_csv_refuses_and_names_the_column(label):
    make, word = UNSUPPORTED[label]
    with pytest.raises(ValueError, match=f"column 'v'.*{word}"):
        write_csv(make(), io.BytesIO())


def test_duration_message_says_what_to_do():
    with pytest.raises(ValueError, match="string, or to a number of seconds"):
        write_csv(pl.DataFrame({"v": [dt.timedelta(seconds=5)]}), io.BytesIO())


def test_message_names_the_column_and_type_without_history():
    with pytest.raises(ValueError, match=r"^column 'v' has Arrow type .*first\.$"):
        write_csv(pl.DataFrame({"v": [[1]]}), io.BytesIO())


@pytest.mark.parametrize(
    "make",
    [
        lambda: pl.DataFrame({"id": [1, 2], "tags": [[1], [2]]}),
        lambda: pd.DataFrame({"id": [1, 2], "blob": [b"x", b"y"]}),
    ],
    ids=["polars", "pandas"],
)
def test_mixed_frame_raises_instead_of_writing_the_good_columns(tmp_path, make):
    """The realistic case: most columns are fine and one is not. The good
    columns used to survive with the bad one blank, which is the hardest
    version of the bug to notice."""
    path = tmp_path / "out.xlsx"
    with pytest.raises(ValueError, match="column '(tags|blob)'"):
        write_worksheet(make(), str(path))
    with pytest.raises(ValueError, match="column '(tags|blob)'"):
        write_csv(make(), str(tmp_path / "out.csv"))
    assert not (tmp_path / "out.csv").exists()


def test_empty_frame_with_an_unsupported_column_still_raises(tmp_path):
    df = pl.DataFrame({"v": []}, schema={"v": pl.List(pl.Int64)})
    with pytest.raises(ValueError, match="column 'v'"):
        write_worksheet(df, str(tmp_path / "out.xlsx"))
    with pytest.raises(ValueError, match="column 'v'"):
        write_csv(df, io.BytesIO())


def test_csv_columns_can_leave_an_unsupported_column_out():
    df = pl.DataFrame({"id": [1], "tags": [[1, 2]]})
    assert csv_lines(df, columns=["id"]) == ["id", "1"]


def test_null_column_is_still_blank(tmp_path):
    df = pl.DataFrame({"id": [1, 2], "nothing": [None, None]})
    assert _values(tmp_path, df) == [[1, None], [2, None]]
    assert csv_lines(df) == ["id,nothing", "1,", "2,"]


@pytest.mark.parametrize(
    "make", [lambda d: pl.DataFrame(d), pd.DataFrame], ids=["polars", "pandas"]
)
def test_null_column_takes_na_rep(tmp_path, make):
    """An all-null column used to be written as "" whatever na_rep said."""
    df = make({"id": [1, 2], "nothing": [None, None]})
    assert _values(tmp_path, df, na_rep="NA") == [[1, "NA"], [2, "NA"]]
    assert csv_lines(df, na_rep="NA") == ["id,nothing", "1,NA", "2,NA"]


def test_float16_follows_the_float_options(tmp_path):
    """It used to skip write_num: NaN became the text "NAN", inf ignored
    inf_value, and float_format was not applied."""
    import pyarrow as pa

    np = pytest.importorskip("numpy")
    table = pa.table({"h": pa.array(np.array([1.5, np.nan, np.inf], dtype=np.float16))})
    cells = [
        row[0] for row in _cells(tmp_path, table, na_rep="NA", inf_value="INF", float_format="0.00")
    ]
    assert [c.value for c in cells] == [1.5, "NA", "INF"]
    assert cells[0].number_format == "0.00"


@pytest.mark.parametrize(
    "value, wording",
    [
        (dt.timedelta(days=1), "no duration type"),
        (pd.Timedelta(1, "s"), "no duration type"),
        ("np-timedelta64", "no duration type"),
        ("np-timedelta64-ns", "no duration type"),
        (b"x", "Convert the column to a string"),
    ],
    ids=["timedelta", "pd-timedelta", "np-timedelta64", "np-timedelta64-ns", "bytes"],
)
def test_records_refuse_what_arrow_refuses(value, wording):
    """These used to be written as their str(); an ns one as its count."""
    if value == "np-timedelta64":
        value = pytest.importorskip("numpy").timedelta64(5, "s")
    elif value == "np-timedelta64-ns":
        value = pytest.importorskip("numpy").timedelta64(5, "ns")
    with pytest.raises(ValueError, match=wording):
        write_worksheet([{"a": value}], io.BytesIO())
    with pytest.raises(ValueError, match=wording):
        write_csv([{"a": value}], io.BytesIO())


def test_records_write_a_numpy_datetime64_as_a_datetime(tmp_path):
    """It used to be written as its text."""
    np = pytest.importorskip("numpy")
    rows = [{"a": np.datetime64("2020-01-02T03:04:05")}, {"a": np.datetime64("NaT", "s")}]
    assert _values(tmp_path, rows, na_rep="NA") == [[dt.datetime(2020, 1, 2, 3, 4, 5)], ["NA"]]
    assert csv_lines(rows) == ["a", "2020-01-02T03:04:05", '""']


@pytest.mark.parametrize(
    "make",
    [
        lambda: pd.DataFrame({"v": pd.Categorical([pd.Timestamp("2024-01-01")])}),
        lambda: pytest.importorskip("pyarrow").table(
            {"v": pytest.importorskip("pyarrow").array([dt.date(2024, 1, 1)]).dictionary_encode()}
        ),
    ],
    ids=["pandas-categorical", "arrow-dictionary"],
)
def test_dictionary_of_dates_gets_the_date_format(tmp_path, make):
    """It used to be written as a bare serial number, 45292."""
    (cell,) = _cells(tmp_path, make())[0]
    assert cell.value == dt.datetime(2024, 1, 1)
    assert cell.number_format == "yyyy-mm-ddThh:mm:ss"


# A mixed object column fails the Arrow export, so the whole frame takes the
# column-by-column path.
MIXED = ["x", 1]


@pytest.mark.parametrize(
    "column, wording",
    [
        (pd.Series([pd.NaT, pd.NaT], dtype="timedelta64[ns]"), "no duration type"),
        (pd.Series(pd.period_range("2026-01", periods=2, freq="M")), "to_timestamp"),
        (pd.Series(pd.interval_range(0, 2)), "Convert the column"),
        (pd.Series([[1], [2]]), "is a list,"),
        (pd.Series([(1,), (2,)]), "is a tuple,"),
        (pd.Series([{"k": 1}, {"k": 2}]), "is a dict,"),
        (pd.Series([{1}, frozenset([2])]), "is a set,"),
        (pd.Series([np.array([1, 2]), np.array([3])], dtype=object), "is an array,"),
        (pd.Series([memoryview(b"ab"), memoryview(b"c")]), "is binary data,"),
        (pd.Series([1 + 2j, 3j]), "complex"),
    ],
    ids=[
        "all-nat-timedelta",
        "period",
        "interval",
        "list",
        "tuple",
        "dict",
        "set",
        "ndarray",
        "memoryview",
        "complex",
    ],
)
@pytest.mark.parametrize("write", [write_worksheet, write_csv])
def test_fallback_refuses_what_arrow_refuses(column, wording, write):
    """These used to be written as their str(), or empty; on CSV, up to 0.9.2."""
    with pytest.raises(ValueError, match=f"column 'a'.*{wording}"):
        write(pd.DataFrame({"a": column, "m": MIXED}), io.BytesIO())


def test_fallback_writes_a_numpy_scalar_in_an_object_column():
    """A 0-d value is a scalar, not an array to refuse."""
    df = pd.DataFrame({"a": pd.Series([np.int64(1), np.float64(2.5)], dtype=object), "m": MIXED})
    assert csv_lines(df) == ["a,m", "1,x", "2.5,1"]


@pytest.mark.parametrize("unit", ["Y", "D", "s"])
def test_a_datetime64_far_past_9999_is_refused_not_wrapped(tmp_path, unit):
    """Year 586578 overflows the cast to microseconds and used to wrap round
    to a date in 2023."""
    far = np.datetime64(586578 - 1970, "Y").astype(f"datetime64[{unit}]")
    with pytest.raises(ValueError, match="outside Excel's calendar"):
        write_worksheet([{"a": far}], io.BytesIO())
    with pytest.raises(ValueError, match="outside the years 1 to 9999"):
        write_csv([{"a": far}], io.BytesIO())
    with pytest.raises(ValueError, match="outside Excel's calendar"):
        write_worksheet([{"a": 1}], str(tmp_path / "c.xlsx"), cells={"C1": far})


@pytest.mark.parametrize("value", [b"ab", bytearray(b"ab"), memoryview(b"ab")], ids=type)
def test_records_refuse_binary_data(value):
    """A memoryview used to be written as its repr, '<memory at 0x...>'."""
    for write in (write_worksheet, write_csv):
        with pytest.raises(ValueError, match=r"record 0, key 'a': .* is binary data"):
            write([{"a": value}], io.BytesIO())


@pytest.mark.parametrize("value", [1 + 2j, "complex128", "complex64"])
def test_records_refuse_a_complex_number(value):
    """numpy's was written as its real part, Python's as text."""
    if isinstance(value, str):
        value = getattr(pytest.importorskip("numpy"), value)(1 + 2j)
    for write in (write_worksheet, write_csv):
        with pytest.raises(ValueError, match=r"record 0, key 'a': .* is a complex number"):
            write([{"a": value}], io.BytesIO())


def test_fallback_names_a_non_string_column():
    """A column named 0 used to raise TypeError on this path."""
    df = pd.DataFrame({0: [1, "a"], "b": [2, 3]})
    buf = io.BytesIO()
    write_worksheet(df, buf)
    buf.seek(0)
    ws = openpyxl.load_workbook(buf).active
    assert [[c.value for c in r] for r in ws.iter_rows()] == [["0", "b"], [1, 2], ["a", 3]]


def test_fallback_reads_columns_by_position():
    """Labels True and 1 are equal, so a lookup by label used to crash."""
    df = pd.DataFrame([[1, 2, "x"], [3, 4, 5]], columns=[True, 1, "m"])
    buf = io.BytesIO()
    write_worksheet(df, buf)
    buf.seek(0)
    ws = openpyxl.load_workbook(buf).active
    assert [[c.value for c in r] for r in ws.iter_rows()] == [
        ["True", "1", "m"],
        [1, 2, "x"],
        [3, 4, 5],
    ]


@pytest.mark.parametrize("unit", ["ps", "fs", "as"])
def test_a_datetime64_in_sub_nanosecond_units_is_written(unit):
    """numpy cannot cast these units to years, and the year check raised
    OverflowError on every one of them."""
    value = np.datetime64(123456789 * 1000 ** ["ps", "fs", "as"].index(unit), unit)
    nat = np.datetime64("NaT", unit)
    want = ["a,b", "1970-01-01T00:00:00.000123,"]
    assert csv_lines([{"a": value, "b": nat}]) == want
    assert csv_lines([{"a": np.array(value), "b": np.array(nat)}]) == want
    df = pd.DataFrame({"a": pd.Series([value], dtype=object), "b": [nat], "m": ["x"]})
    assert csv_lines(df) == ["a,b,m", "1970-01-01T00:00:00.000123,,x"]
    write_worksheet([{"a": value, "b": nat}], io.BytesIO())
    write_worksheet(df, io.BytesIO())


def test_a_pandas_column_named_get_column_is_not_taken_for_polars(tmp_path):
    """Polars was detected by a `get_column` attribute, which such a pandas
    frame has: the fallback then called polars methods on it."""
    df = pd.DataFrame({"get_column": [1, 2], "m": MIXED})
    assert csv_lines(df) == ["get_column,m", "1,x", "2,1"]
    write_worksheet(df, str(tmp_path / "out.xlsx"))
    sheet = openpyxl.load_workbook(tmp_path / "out.xlsx").active
    assert [c.value for c in sheet["A"]] == ["get_column", 1, 2]
