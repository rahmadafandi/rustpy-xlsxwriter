"""What happens when a DataFrame advertises Arrow but cannot deliver it.

pandas 3 always exposes ``__arrow_c_stream__``, but calling it raises
``ImportError`` when pyarrow is not installed — a very common setup, since
pyarrow is an optional pandas dependency. That used to produce a file with
only the header row: no rows, no error, no warning.

The stubs here fail the same way without needing pyarrow to be absent, so the
regression stays covered wherever the suite runs.
"""

import datetime
import io

import openpyxl
import pytest
from conftest import Positional, StubSeries

from rustpy_xlsxwriter import FastExcel, write_worksheet

_Series = StubSeries


class _Dtype:
    def __init__(self, kind):
        self.kind = kind

    def __str__(self):
        return {
            "i": "Int64",
            "u": "UInt64",
            "f": "Float64",
            "b": "Boolean",
            "O": "String",
            "M": "Datetime",
            "T": "Time",
        }[self.kind]


class _BrokenArrowFrame(Positional):
    """Pandas-shaped, and its Arrow stream raises like pandas without pyarrow."""

    def __init__(self, data, kinds):
        self._data = data
        self.columns = list(data)
        self.dtypes = [_Dtype(k) for k in kinds]

    def __arrow_c_stream__(self, requested_schema=None):
        raise ImportError("`Import pyarrow` failed.  Use pip or conda to install")

    def __len__(self):
        return len(next(iter(self._data.values())))

    def __getitem__(self, key):
        return _Series(self._data[key])


class _BrokenArrowPolarsFrame(_BrokenArrowFrame):
    """Same, but with the Polars accessor so the other branch is exercised."""

    columns: list

    def get_column(self, name):
        return _Series(self._data[name])

    def __getitem__(self, key):  # pragma: no cover - must not be reached
        raise AssertionError("polars frames must go through get_column")


DATA = {
    "name": ["a", "b", "c"],
    "score": [1.5, 2.5, 3.5],
    "count": [1, 2, 3],
}
KINDS = ["O", "f", "i"]


@pytest.mark.parametrize(
    "frame_cls", [_BrokenArrowFrame, _BrokenArrowPolarsFrame], ids=["pandas", "polars"]
)
def test_rows_are_written_when_the_arrow_stream_fails(tmp_path, frame_cls):
    """The regression: this used to write the header and drop every row."""
    path = tmp_path / "fallback.xlsx"
    write_worksheet(frame_cls(DATA, KINDS), str(path))

    ws = openpyxl.load_workbook(path).active
    assert [c.value for c in ws[1]] == ["name", "score", "count"]
    assert [c.value for c in ws[2]] == ["a", 1.5, 1]
    assert [c.value for c in ws[4]] == ["c", 3.5, 3]
    assert ws.max_row == 4


def test_fallback_honours_formatting_options(tmp_path):
    """It goes through the normal writer, so the options still apply."""
    path = tmp_path / "styled.xlsx"
    write_worksheet(
        _BrokenArrowFrame(DATA, KINDS),
        str(path),
        float_format="0.00",
        banded_rows="#F2F2F2",
        autofilter=True,
        totals_row={"count": "sum"},
    )

    ws = openpyxl.load_workbook(path).active
    assert ws.cell(row=2, column=2).number_format == "0.00"
    assert ws.cell(row=3, column=1).fill.fgColor.rgb == "FFF2F2F2"
    assert ws.auto_filter.ref == "A1:C4"
    assert ws["C5"].value == "=SUBTOTAL(109,C2:C4)"


def test_fallback_handles_datetimes(tmp_path):
    path = tmp_path / "dates.xlsx"
    frame = _BrokenArrowFrame({"when": [datetime.datetime(2026, 1, d) for d in (1, 2)]}, ["M"])
    write_worksheet(frame, str(path))

    ws = openpyxl.load_workbook(path).active
    assert ws["A2"].value == datetime.datetime(2026, 1, 1)
    assert ws["A3"].value == datetime.datetime(2026, 1, 2)


def test_fallback_through_the_builder(tmp_path):
    path = tmp_path / "builder.xlsx"
    FastExcel(str(path)).sheet("S", _BrokenArrowFrame(DATA, KINDS)).save()
    assert openpyxl.load_workbook(path)["S"].max_row == 4


class _NotAFrame:
    """Advertises the stream but is not tabular — nothing to fall back to."""

    def __arrow_c_stream__(self, requested_schema=None):
        raise ImportError("no pyarrow")


def test_unusable_object_raises_the_original_error(tmp_path):
    """Better a clear failure than a silently empty file."""
    with pytest.raises(Exception, match="pyarrow"):
        write_worksheet(_NotAFrame(), str(tmp_path / "bad.xlsx"))


def test_real_dataframes_still_take_the_arrow_path(tmp_path):
    """The fallback must not shadow the fast path when Arrow works."""
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    path = tmp_path / "arrow.xlsx"
    write_worksheet(pd.DataFrame(DATA), str(path))

    ws = openpyxl.load_workbook(path).active
    assert ws.max_row == 4
    assert [c.value for c in ws[2]] == ["a", 1.5, 1]


# --- input that cannot be iterated at all ---------------------------------
# Same failure shape as the Arrow one: the loop used to be skipped on error,
# leaving an empty file and a successful return.


class _NotIterable:
    pass


@pytest.mark.parametrize(
    "data", [42, None, _NotIterable(), 3.5], ids=["int", "none", "object", "float"]
)
def test_non_iterable_input_raises(tmp_path, data):
    from rustpy_xlsxwriter import write_csv

    for writer, suffix in ((write_worksheet, ".xlsx"), (write_csv, ".csv")):
        path = tmp_path / f"bad{suffix}"
        with pytest.raises(TypeError, match="must be an iterable of dicts"):
            writer(data, str(path))


def test_iterable_of_non_dicts_still_names_the_real_problem(tmp_path):
    """A set is iterable, so it must fail on the items, not on iteration."""
    with pytest.raises(TypeError, match="must be dictionaries"):
        write_worksheet({1, 2, 3}, str(tmp_path / "bad.xlsx"))


def test_empty_input_is_still_valid(tmp_path):
    """An empty list is not an error — it just has no rows."""
    path = tmp_path / "empty.xlsx"
    write_worksheet([], str(path))
    assert openpyxl.load_workbook(path).active.max_row == 1


def test_generator_input_is_still_accepted(tmp_path):
    path = tmp_path / "gen.xlsx"
    write_worksheet((r for r in [{"a": 1}, {"a": 2}]), str(path))
    assert openpyxl.load_workbook(path).active.max_row == 3


# --- the column kinds the fallback had never been handed -------------------
#
# `classify_scalar` maps a dtype letter onto a ScalarKind, and each kind picks
# a different writer. Only 'O', 'f', 'i' and — on the pandas stub alone — 'M'
# had ever reached it, so booleans went through code no test ran, and the
# polars branch had never seen a datetime.


@pytest.mark.parametrize(
    "frame_cls", [_BrokenArrowFrame, _BrokenArrowPolarsFrame], ids=["pandas", "polars"]
)
def test_fallback_handles_booleans(tmp_path, frame_cls):
    path = tmp_path / "bools.xlsx"
    write_worksheet(frame_cls({"flag": [True, False, True]}, ["b"]), str(path))

    ws = openpyxl.load_workbook(path).active
    assert [ws.cell(r, 1).value for r in (2, 3, 4)] == [True, False, True]


@pytest.mark.parametrize(
    "frame_cls", [_BrokenArrowFrame, _BrokenArrowPolarsFrame], ids=["pandas", "polars"]
)
def test_fallback_handles_datetimes_on_both_shapes(tmp_path, frame_cls):
    """The polars branch reads through get_column, so it needs its own pass."""
    path = tmp_path / "dates2.xlsx"
    frame = frame_cls({"when": [datetime.datetime(2026, 3, d) for d in (4, 5)]}, ["M"])
    write_worksheet(frame, str(path))

    ws = openpyxl.load_workbook(path).active
    assert ws["A2"].value == datetime.datetime(2026, 3, 4)
    assert ws["A3"].value == datetime.datetime(2026, 3, 5)


@pytest.mark.parametrize(
    "frame_cls", [_BrokenArrowFrame, _BrokenArrowPolarsFrame], ids=["pandas", "polars"]
)
def test_fallback_handles_plain_dates(tmp_path, frame_cls):
    """A date is not a datetime; it takes the other branch of the same arm."""
    path = tmp_path / "plaindates.xlsx"
    frame = frame_cls({"d": [datetime.date(2026, 3, 4), datetime.date(2026, 3, 5)]}, ["M"])
    write_worksheet(frame, str(path))

    ws = openpyxl.load_workbook(path).active
    assert ws["A2"].value == datetime.datetime(2026, 3, 4)


@pytest.mark.parametrize(
    "frame_cls", [_BrokenArrowFrame, _BrokenArrowPolarsFrame], ids=["pandas", "polars"]
)
def test_fallback_handles_unsigned_integers(tmp_path, frame_cls):
    """'u' and 'i' share an arm; only 'i' had ever been through it."""
    path = tmp_path / "unsigned.xlsx"
    write_worksheet(frame_cls({"n": [1, 2, 3]}, ["u"]), str(path))

    ws = openpyxl.load_workbook(path).active
    assert [ws.cell(r, 1).value for r in (2, 3, 4)] == [1, 2, 3]


@pytest.mark.parametrize(
    "frame_cls", [_BrokenArrowFrame, _BrokenArrowPolarsFrame], ids=["pandas", "polars"]
)
def test_fallback_handles_none(tmp_path, frame_cls):
    path = tmp_path / "nones.xlsx"
    write_worksheet(frame_cls({"v": [1, None, 3]}, ["O"]), str(path))

    ws = openpyxl.load_workbook(path).active
    assert [ws.cell(r, 1).value for r in (2, 3, 4)] == [1, None, 3]


def test_fallback_writes_pandas_na_in_an_integer_column_as_missing(tmp_path):
    import warnings

    import pandas as pd

    path = tmp_path / "na.xlsx"
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        write_worksheet(_BrokenArrowFrame({"v": [1, pd.NA, 3]}, ["i"]), str(path), na_rep="-")
    ws = openpyxl.load_workbook(path).active
    assert [ws.cell(r, 1).value for r in (2, 3, 4)] == [1, "-", 3]


def test_real_pandas_without_pyarrow_writes_every_missing_marker_as_na_rep(tmp_path):
    """Only an integer column used to check for pd.NA: a nullable boolean or
    Float64 NA and a datetime NaT raised TypeError, and string NA became "<NA>"."""
    from unittest import mock

    pd = pytest.importorskip("pandas")
    df = pd.DataFrame(
        {
            "b": pd.array([True, None], dtype="boolean"),
            "f": pd.array([1.5, None], dtype="Float64"),
            "d": pd.to_datetime(["2020-01-01", None]),
            "s": pd.array(["x", None], dtype="string"),
        }
    )
    path = tmp_path / "missing.xlsx"
    with mock.patch.object(
        pd.DataFrame, "__arrow_c_stream__", side_effect=ImportError("no pyarrow"), create=True
    ):
        write_worksheet(df, str(path), na_rep="NA")
    ws = openpyxl.load_workbook(path).active
    assert [c.value for c in ws[2]] == [True, 1.5, datetime.datetime(2020, 1, 1), "x"]
    assert [c.value for c in ws[3]] == ["NA"] * 4


def test_polars_fallback_leaves_a_time_column_general(tmp_path):
    """The datetime column format showed its header and empty cells as
    dates; the cells carry the time format, as on the other paths."""
    path = tmp_path / "time.xlsx"
    write_worksheet(
        _BrokenArrowPolarsFrame({"t": [datetime.time(1, 2, 3), None]}, ["T"]), str(path)
    )
    ws = openpyxl.load_workbook(path).active
    assert ws.column_dimensions["A"].number_format == "General"
    assert ws["A2"].value == datetime.time(1, 2, 3)
    assert ws["A2"].number_format == "hh:mm:ss"


def test_fallback_refuses_a_polars_duration_like_arrow(tmp_path):
    """It used to be written as str(timedelta)."""
    frame = _BrokenArrowPolarsFrame({"d": [datetime.timedelta(days=1)]}, ["M"])
    with pytest.raises(ValueError, match="column 'd'.*no duration type"):
        write_worksheet(frame, str(tmp_path / "dur.xlsx"))


@pytest.mark.parametrize("output_format", ["xlsx", "csv"])
def test_polars_null_column_takes_the_arrow_path(monkeypatch, output_format):
    """polars exports a Null column in a form the Arrow reader refused, which
    sent the whole frame down the slow per-column path."""
    pl = pytest.importorskip("polars")
    frame = pl.DataFrame({"a": [1, 2], "b": pl.Series([None, None], dtype=pl.Null)})

    def no_fallback(*_args):
        raise AssertionError("took the fallback path")

    monkeypatch.setattr(pl.DataFrame, "get_column", no_fallback)
    buf = io.BytesIO()
    FastExcel(buf, output_format=output_format).format(na_rep="NA").sheet("S", frame).save()
    if output_format == "csv":
        assert buf.getvalue() == b"a,b\n1,NA\n2,NA\n"
    else:
        ws = openpyxl.load_workbook(buf).active
        assert [[c.value for c in r] for r in ws.iter_rows()] == [["a", "b"], [1, "NA"], [2, "NA"]]


def test_a_stream_that_is_not_a_capsule_raises_a_clear_error(tmp_path):
    """The failed capsule lookup used to leave its error set, so the next
    Python call raised a SystemError."""

    class NotACapsule:
        def __arrow_c_stream__(self, requested_schema=None):
            return 5

    with pytest.raises(ValueError, match="did not return an 'arrow_array_stream' PyCapsule"):
        write_worksheet(NotACapsule(), str(tmp_path / "out.xlsx"))
