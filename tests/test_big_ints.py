"""Integers past 2^53 go to xlsx as text, since a 64-bit float cannot hold
every integer beyond it and a number cell would change the digits. One
warning per column says so. CSV writes every integer's exact digits."""

import io
import warnings

import numpy as np
import openpyxl
import pandas as pd
import pytest
from conftest import pl

from rustpy_xlsxwriter import write_csv, write_worksheet, write_worksheets

LIMIT = 2**53
VALUES = [LIMIT, LIMIT + 1, -LIMIT - 1, LIMIT + 2]
EXPECTED = [LIMIT, "9007199254740993", "-9007199254740993", "9007199254740994"]


def _read(data, **kwargs):
    buf = io.BytesIO()
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        write_worksheet(data, buf, **kwargs)
    buf.seek(0)
    sheet = openpyxl.load_workbook(buf).active
    return [r[0].value for r in sheet.iter_rows(min_row=2)], [str(w.message) for w in caught]


@pytest.mark.parametrize(
    "data",
    [
        lambda: [{"n": v} for v in VALUES],
        lambda: [{"n": np.int64(v)} for v in VALUES],
        lambda: pd.DataFrame({"n": np.array(VALUES, dtype="int64")}),
        lambda: pd.DataFrame({"n": pd.Series(VALUES, dtype=object)}),
        lambda: pl.DataFrame({"n": VALUES}),
    ],
    ids=["records", "numpy", "pandas", "pandas-object", "polars"],
)
def test_past_two_to_the_53_is_text_with_one_warning(data):
    got, warned = _read(data())
    assert got == EXPECTED
    assert warned == [
        "sheet 'Sheet1', column 'n': 3 integers beyond 2^53 written as text, since "
        "Excel stores numbers as 64-bit floats and would change their digits"
    ]


@pytest.mark.parametrize(
    "data",
    [
        [{"n": 2**64 + 5}],
        [{"n": np.uint64(2**64 - 1)}],
        pd.DataFrame({"n": np.array([2**64 - 1], dtype="uint64")}),
    ],
    ids=["python-int", "numpy-uint64", "pandas-uint64"],
)
def test_past_64_bits_is_text_too(data):
    got, warned = _read(data)
    assert got == [str(data["n"][0] if isinstance(data, pd.DataFrame) else data[0]["n"])]
    assert len(warned) == 1


def test_small_integers_stay_numbers_without_a_warning():
    got, warned = _read([{"n": 5}, {"n": np.int32(7)}, {"n": -LIMIT}])
    assert got == [5, 7, -LIMIT]
    assert warned == []


def test_the_warning_names_each_sheet():
    with pytest.warns(UserWarning) as caught:
        write_worksheets([("A", [{"x": 1}]), ("B", [{"y": LIMIT + 1}])], io.BytesIO())
    assert [str(w.message).split(":")[0] for w in caught] == ["sheet 'B', column 'y'"]


def test_csv_writes_the_exact_digits():
    buf = io.BytesIO()
    write_csv(
        [{"big": 2**64 + 5, "past": LIMIT + 1, "np": np.int64(5), "u": np.uint64(2**64 - 1)}],
        buf,
    )
    assert (
        buf.getvalue()
        == b"big,past,np,u\n18446744073709551621,9007199254740993,5,18446744073709551615\n"
    )


def test_a_float_ndarray_in_an_object_column_is_still_a_float():
    buf = io.BytesIO()
    write_worksheet([{"n": np.array(1.5)}], buf)
    buf.seek(0)
    assert openpyxl.load_workbook(buf).active["A2"].value == 1.5
