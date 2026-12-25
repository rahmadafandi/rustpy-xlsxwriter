"""A dict, str or bytes as a sheet's data is refused with a TypeError that
says what to pass instead."""

import io

import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

DICT = "a dict is not a list of rows: wrap one row as \\[row\\]"
TEXT = "a str or bytes is not a list of rows"


@pytest.mark.parametrize("data, match", [({"a": [1]}, DICT), ("abc", TEXT), (b"abc", TEXT)])
def test_refused_everywhere(data, match):
    with pytest.raises(TypeError, match=match):
        write_worksheet(data, io.BytesIO())
    with pytest.raises(TypeError, match=match):
        write_worksheets([("S", data)], io.BytesIO())
    with pytest.raises(TypeError, match=match):
        FastExcel(io.BytesIO()).sheet("S", data)
    with pytest.raises(TypeError, match=match):
        FastExcel(io.BytesIO(), output_format="csv").sheet("S", data)
