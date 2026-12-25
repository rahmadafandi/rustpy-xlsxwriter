"""Timezone-aware datetimes in xlsx: always the local wall clock.

Excel has no timezone, so something has to be dropped. The rule is one
sentence: an aware datetime is written as its own local wall clock. 12:00 UTC
converted to Asia/Jakarta is written as 19:00, which is what the frame shows
when printed, and what polars' ``replace_time_zone(None)`` and pandas'
``tz_localize(None)`` give.

A Python ``datetime`` always worked that way. The Arrow path used to write
the UTC time instead, so the same data gave different cells depending on
whether it arrived as dicts or as a DataFrame. The conversion now happens in
Python, with the DataFrame library's own methods, before the Arrow export.
CSV keeps the instant with its offset, and is unchanged.
"""

import datetime as dt
import io

import openpyxl
import pytest
from conftest import pl
from openpyxl.utils.datetime import from_excel

from rustpy_xlsxwriter import FastExcel, write_csv, write_worksheet, write_worksheets
from rustpy_xlsxwriter._timezones import arrow_ready, frame_kind, local_wall_clock

pd = pytest.importorskip("pandas")
pa = pytest.importorskip("pyarrow")

UTC_NOON = dt.datetime(2026, 1, 1, 12, tzinfo=dt.timezone.utc)
PLUS_7 = dt.timezone(dt.timedelta(hours=7))
LOCAL = dt.datetime(2026, 1, 1, 19)


def _values(tmp_path, data, **kwargs):
    path = tmp_path / "out.xlsx"
    write_worksheet(data, str(path), **kwargs)
    return [
        [c.value for c in row] for row in openpyxl.load_workbook(path).active.iter_rows(min_row=2)
    ]


def _frame(source):
    return {
        "polars": lambda: pl.DataFrame({"id": [1], "t": [UTC_NOON]}).with_columns(
            pl.col("t").dt.convert_time_zone("Asia/Jakarta")
        ),
        "pandas-tz-dtype": lambda: pd.DataFrame(
            {"id": [1], "t": pd.Series([UTC_NOON]).dt.tz_convert("Asia/Jakarta")}
        ),
        "pandas-arrow-dtype": lambda: pd.DataFrame(
            {
                "id": [1],
                "t": pd.array(
                    [UTC_NOON], dtype=pd.ArrowDtype(pa.timestamp("us", tz="Asia/Jakarta"))
                ),
            }
        ),
        "pandas-object": lambda: pd.DataFrame(
            {"id": [1], "t": pd.Series([dt.datetime(2026, 1, 1, 19, tzinfo=PLUS_7)], dtype=object)}
        ),
        "records": lambda: [{"id": 1, "t": UTC_NOON.astimezone(PLUS_7)}],
    }[source]()


SOURCES = ["polars", "pandas-tz-dtype", "pandas-arrow-dtype", "pandas-object", "records"]


@pytest.mark.parametrize("source", SOURCES)
def test_every_input_writes_the_local_wall_clock(tmp_path, source):
    assert _values(tmp_path, _frame(source)) == [[1, LOCAL]]


def test_matches_the_libraries_own_zone_drop():
    frame = _frame("polars")
    assert frame.with_columns(pl.col("t").dt.replace_time_zone(None))["t"][0] == LOCAL
    series = _frame("pandas-tz-dtype")["t"]
    assert series.dt.tz_localize(None)[0] == pd.Timestamp(LOCAL)


def test_object_column_with_mixed_offsets_keeps_each_wall_clock(tmp_path):
    """pyarrow would coerce such a column to its first value's zone; each
    value keeps its own wall clock instead, as a list of dicts does."""
    values = [
        dt.datetime(2026, 1, 1, 12, tzinfo=PLUS_7),
        dt.datetime(2026, 1, 1, 12, tzinfo=dt.timezone.utc),
    ]
    df = pd.DataFrame({"t": pd.Series(values, dtype=object)})
    assert _values(tmp_path, df) == [[dt.datetime(2026, 1, 1, 12)]] * 2


def test_object_column_with_a_non_string_label(tmp_path):
    """The writer names columns by their Arrow field name, ``"0"`` here."""
    df = pd.DataFrame({0: pd.Series([dt.datetime(2026, 1, 1, 19, tzinfo=PLUS_7)], dtype=object)})
    assert _values(tmp_path, df) == [[LOCAL]]


def test_polars_column_name_that_looks_like_a_regex(tmp_path):
    aware = pl.Series("t", [UTC_NOON]).dt.convert_time_zone("Asia/Jakarta")
    df = pl.DataFrame([aware.alias("^t.*$"), aware.alias("t1")])
    assert _values(tmp_path, df) == [[LOCAL, LOCAL]]


def test_category_column_writes_the_local_wall_clock(tmp_path):
    aware = pd.Series([UTC_NOON]).dt.tz_convert("Asia/Jakarta").astype("category")
    out = local_wall_clock(pd.DataFrame({"t": aware}))
    assert out["t"].dtype == "category"
    assert list(out["t"]) == [pd.Timestamp(LOCAL)]
    # Read as a serial number too: the cell's date format is not under test.
    (value,) = _values(tmp_path, pd.DataFrame({"t": aware}))[0]
    if isinstance(value, float):
        value = from_excel(value)
    assert value == LOCAL


def _category_frames():
    jakarta = pd.Series([UTC_NOON]).dt.tz_convert("Asia/Jakarta")
    arrow = jakarta.astype(pd.ArrowDtype(pa.timestamp("us", tz="Asia/Jakarta")))
    return {
        # Categories that are a plain ``Index``, not a ``DatetimeIndex``.
        "arrow-dtype": arrow.astype("category"),
        "object": pd.Categorical(pd.Series([UTC_NOON.astimezone(PLUS_7)], dtype=object)),
        # Two offsets: one wall clock each, which renaming would merge.
        "object-mixed": pd.Categorical(
            pd.Series(
                [UTC_NOON.astimezone(PLUS_7), LOCAL.replace(tzinfo=dt.timezone.utc)], dtype=object
            )
        ),
    }


@pytest.mark.parametrize("kind", ["arrow-dtype", "object", "object-mixed"])
def test_category_whose_categories_are_not_a_datetime_index(tmp_path, kind):
    column = _category_frames()[kind]
    df = pd.DataFrame({"t": column})
    values = [row[0] for row in _values(tmp_path, df)]
    assert values == [LOCAL] * len(df)
    # CSV keeps the instant, as for any DataFrame column.
    buf = io.BytesIO()
    write_csv(df, buf)
    want = [v.astimezone(dt.timezone.utc).isoformat() for v in df["t"]]
    assert buf.getvalue().decode().splitlines()[1:] == want


def test_category_whose_wall_clocks_repeat_at_the_end_of_dst(tmp_path):
    """01:30 EDT and 01:30 EST are two categories with one wall clock."""
    times = pd.DatetimeIndex(["2026-11-01 05:30", "2026-11-01 06:30"], tz="UTC").tz_convert(
        "America/New_York"
    )
    df = pd.DataFrame({"t": pd.Series(times).astype("category")})
    assert _values(tmp_path, df) == [[dt.datetime(2026, 11, 1, 1, 30)]] * 2


@pytest.mark.parametrize(
    "label, other", [((2024, "ts"), (2024, "v")), (b"ts", b"v")], ids=["tuple", "bytes"]
)
def test_object_column_with_a_label_pyarrow_names_its_own_way(tmp_path, label, other):
    """pyarrow names ``(2024, "ts")`` as ``"('2024', 'ts')"`` and decodes
    ``b"ts"``, neither of which is ``str(label)``."""
    df = pd.DataFrame({label: pd.Series([UTC_NOON.astimezone(PLUS_7)], dtype=object), other: [1]})
    assert _values(tmp_path, df) == [[LOCAL, 1]]


def test_nulls_in_an_aware_column(tmp_path):
    df = pl.DataFrame({"t": [UTC_NOON, None]}).with_columns(
        pl.col("t").dt.convert_time_zone("Asia/Jakarta")
    )
    assert _values(tmp_path, df, na_rep="-") == [[LOCAL], ["-"]]


def test_caller_frame_is_not_modified(tmp_path):
    frames = {k: _frame(k) for k in ("polars", "pandas-tz-dtype")}
    _values(tmp_path, frames["polars"])
    _values(tmp_path, frames["pandas-tz-dtype"])
    assert frames["polars"].schema["t"].time_zone == "Asia/Jakarta"
    assert str(frames["pandas-tz-dtype"]["t"].dtype.tz) == "Asia/Jakarta"


def test_through_write_worksheets_and_fastexcel(tmp_path):
    frame = _frame("polars")
    path = tmp_path / "multi.xlsx"
    write_worksheets([("A", frame), ("B", frame)], str(path))
    assert openpyxl.load_workbook(path)["B"]["B2"].value == LOCAL
    path = tmp_path / "fast.xlsx"
    FastExcel(str(path)).sheet("S", frame).save()
    assert openpyxl.load_workbook(path).active["B2"].value == LOCAL


def test_raw_arrow_stream_with_an_aware_column_raises(tmp_path):
    table = pa.table(
        {"id": [1], "t": pa.array([UTC_NOON], type=pa.timestamp("us", tz="Asia/Jakarta"))}
    )
    with pytest.raises(
        ValueError, match=r"column 't' is timezone-aware \(Asia/Jakarta\).*DataFrame"
    ):
        write_worksheet(table, str(tmp_path / "out.xlsx"))


def test_raw_arrow_stream_with_a_dictionary_aware_column_raises(tmp_path):
    """It used to be written with its UTC wall clock."""
    column = pa.array([UTC_NOON], type=pa.timestamp("us", tz="Asia/Jakarta")).dictionary_encode()
    with pytest.raises(ValueError, match=r"column 't' is timezone-aware \(Asia/Jakarta\)"):
        write_worksheet(pa.table({"t": column}), str(tmp_path / "out.xlsx"))


def test_raw_arrow_stream_fixed_with_local_timestamp(tmp_path):
    import pyarrow.compute as pc

    column = pa.array([UTC_NOON], type=pa.timestamp("us", tz="Asia/Jakarta"))
    assert _values(tmp_path, pa.table({"t": pc.local_timestamp(column)})) == [[LOCAL]]


def test_raw_arrow_stream_aware_column_left_out_by_columns(tmp_path):
    table = pa.table({"id": [1], "t": pa.array([UTC_NOON], type=pa.timestamp("us", tz="UTC"))})
    assert _values(tmp_path, table, columns=["id"]) == [[1]]


def test_raw_arrow_stream_naive_is_fine(tmp_path):
    table = pa.table({"t": pa.array([dt.datetime(2026, 1, 1, 19)], type=pa.timestamp("us"))})
    assert _values(tmp_path, table) == [[LOCAL]]


def test_csv_is_unchanged():
    buf = io.BytesIO()
    write_csv(_frame("polars"), buf)
    assert buf.getvalue() == b"id,t\n1,2026-01-01T12:00:00+00:00\n"


def test_csv_writes_an_object_column_as_utc():
    """As documented: unlike a list of dicts, the offset is not kept."""
    buf = io.BytesIO()
    write_csv(_frame("pandas-object"), buf)
    assert buf.getvalue() == b"id,t\n1,2026-01-01T12:00:00+00:00\n"


# --- the helper itself ----------------------------------------------------


@pytest.mark.parametrize(
    "frame",
    [
        lambda: pl.DataFrame({"a": [1], "t": [dt.datetime(2026, 1, 1)]}),
        lambda: pd.DataFrame({"a": [1], "t": [dt.datetime(2026, 1, 1)]}),
    ],
    ids=["polars", "pandas"],
)
def test_naive_frame_comes_back_as_the_same_object(frame):
    frame = frame()
    assert local_wall_clock(frame) is frame


def test_only_aware_columns_are_rewritten():
    df = pd.DataFrame(
        {
            "keep": [dt.datetime(2026, 1, 1)],
            "t": pd.Series([UTC_NOON]).dt.tz_convert("Asia/Jakarta"),
        }
    )
    out = local_wall_clock(df)
    assert out is not df
    assert out["keep"].dtype == df["keep"].dtype
    assert out["t"].dt.tz is None and out["t"][0] == pd.Timestamp(LOCAL)


def test_other_objects_pass_through_or_report_none():
    table = pa.table({"t": [1]})
    assert local_wall_clock(table) is table
    assert local_wall_clock(table, [0]) is None


class _PandasSubclass(pd.DataFrame):
    pass


def _polars_subclass(*args):
    class _PolarsSubclass(pl.DataFrame):
        pass

    return _PolarsSubclass(*args)


def test_frame_kind_counts_subclasses():
    assert frame_kind(_PandasSubclass({"a": [1]})) == "pandas"
    assert frame_kind(_polars_subclass({"a": [1]})) == "polars"
    assert frame_kind(pa.table({"a": [1]})) is None
    assert frame_kind([{"a": 1}]) is None


def test_dataframe_subclass_writes_the_local_wall_clock(tmp_path):
    assert _values(tmp_path, _PandasSubclass(_frame("pandas-tz-dtype"))) == [[1, LOCAL]]
    assert _values(tmp_path, _polars_subclass(_frame("polars"))) == [[1, LOCAL]]


def test_polars_subclass_null_column_is_made_arrow_ready():
    frame = _polars_subclass({"a": [1], "n": [None]})
    assert arrow_ready(frame).schema["n"] == pl.String


def test_dictionary_encoded_arrow_dtype_writes_the_local_wall_clock(tmp_path):
    """From ``to_pandas(types_mapper=pd.ArrowDtype)`` on a dictionary column."""
    encoded = pa.array([UTC_NOON], type=pa.timestamp("us", tz="Asia/Jakarta")).dictionary_encode()
    df = pd.DataFrame({"t": pd.arrays.ArrowExtensionArray(pa.chunked_array([encoded]))})
    assert _values(tmp_path, df) == [[LOCAL]]


def test_labels_that_compare_equal_but_print_differently(tmp_path):
    """pandas treats ``True == 1`` as one label; the headers are still distinct."""
    df = pd.DataFrame({"x": [1], "y": _frame("pandas-tz-dtype")["t"]})
    df.columns = [True, 1]
    assert _values(tmp_path, df) == [[1, LOCAL]]
    df.columns = [1, "1"]
    with pytest.raises(ValueError, match="two columns named '1'"):
        _values(tmp_path, df)


# pyarrow types an object column from its first value; a later value of
# another kind has to reach the column-by-column writer, not be converted.
def _first_column(data):
    import openpyxl

    buf = io.BytesIO()
    write_worksheet(data, buf)
    return [c.value for c in openpyxl.load_workbook(buf).active["A"]][1:]


def test_datetime_after_date_in_object_column_keeps_its_time():
    import pandas as pd

    vals = [dt.date(2020, 1, 1), None, dt.datetime(2020, 1, 1, 5, 30)]
    for col in (vals, pd.Categorical(vals)):
        df = pd.DataFrame({"a": col})
        assert _first_column(df)[2] == dt.datetime(2020, 1, 1, 5, 30)


def test_aware_after_naive_in_object_column_keeps_its_wall_clock():
    import pandas as pd

    tz7 = dt.timezone(dt.timedelta(hours=7))
    vals = [dt.datetime(2020, 1, 1, 1), dt.datetime(2020, 1, 1, 2, tzinfo=tz7)]
    df = pd.DataFrame({"a": vals})
    assert _first_column(df) == _first_column(df.to_dict("records"))
    assert _first_column(df)[1] == dt.datetime(2020, 1, 1, 2)


def test_aware_arrow_dtype_column_writes_its_wall_clock():
    import pandas as pd

    pytest.importorskip("pyarrow")
    s = pd.Series(pd.to_datetime(["2024-01-01 12:00", None]).tz_localize("UTC")).dt.tz_convert(
        "Asia/Jakarta"
    )
    col = s.astype("timestamp[us, tz=Asia/Jakarta][pyarrow]")
    for c in (col, pd.Categorical(col)):
        got = _first_column(pd.DataFrame({"t": c}))
        assert got[0] == dt.datetime(2024, 1, 1, 19)


@pytest.mark.parametrize(
    "values",
    [
        [dt.datetime(2024, 2, 1), 7],
        [dt.date(2024, 2, 1), 7],
        [dt.datetime(2024, 2, 1), "x"],
        [dt.time(1, 2), 5],
    ],
)
def test_a_number_or_text_after_a_temporal_value_is_not_converted(values):
    import io

    import openpyxl
    import pandas as pd

    from rustpy_xlsxwriter import write_csv

    frame = pd.DataFrame({"a": pd.Series(values, dtype=object)})
    buf = io.BytesIO()
    write_worksheet(frame, buf)
    ws = openpyxl.load_workbook(buf).active
    assert ws["A3"].value in (7, 5, "x")
    out = io.BytesIO()
    write_csv(frame, out)
    assert out.getvalue().split(b"\n")[2] in (b"7", b"5", b"x")


def test_a_bool_among_floats_and_uuids_in_object_columns_are_written_as_given():
    import uuid

    import openpyxl
    import pandas as pd

    frame = pd.DataFrame({"x": pd.Series([0.5, True, False], dtype=object)})
    out = io.BytesIO()
    write_csv(frame, out)
    assert out.getvalue() == b"x\n0.5\ntrue\nfalse\n"
    buf = io.BytesIO()
    write_worksheet(frame, buf)
    assert openpyxl.load_workbook(buf).active["A3"].value is True

    frame = pd.DataFrame({"u": [uuid.UUID(int=1)] * 2})
    out = io.BytesIO()
    write_csv(frame, out)
    assert out.getvalue().split(b"\n")[1] == b"00000000-0000-0000-0000-000000000001"


def test_misread_timestamp_fast_path_still_finds_a_mismatch():
    import pandas as pd

    from rustpy_xlsxwriter._timezones import misread_timestamp

    naive = dt.datetime(2024, 1, 1, 12)
    aware = naive.replace(tzinfo=dt.timezone.utc)
    day = dt.date(2024, 1, 1)

    def find(values, kind):
        return misread_timestamp(pd.DataFrame({"a": pd.Series(values, dtype=object)}), [(0, kind)])

    assert find([day, None, day], "date") is None
    assert find([naive, naive], "naive") is None
    assert find([aware, aware], "aware") is None
    assert find([naive, aware], "naive") == (0, aware, False)
    assert find([aware, naive], "aware") == (0, naive, False)
    assert find([naive, naive], "date") == (0, naive, False)
    assert find([day, naive], "date") == (0, naive, False)
