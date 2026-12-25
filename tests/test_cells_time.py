"""A ``datetime.time`` in ``cells`` and ``merge_ranges`` is a time cell."""

import datetime
import io

import openpyxl

from rustpy_xlsxwriter import Format, write_worksheet

T = datetime.time(9, 30)


def _a1(**kwargs):
    buf = io.BytesIO()
    write_worksheet([{"a": 1}], buf, header_row=2, **kwargs)
    buf.seek(0)
    cell = openpyxl.load_workbook(buf).active["A1"]
    return cell.value, cell.number_format


def test_cells_time():
    assert _a1(cells={"A1": T}) == (T, "hh:mm:ss")


def test_cells_time_keeps_its_own_number_format():
    fmt = Format().set_num_format("hh:mm")
    assert _a1(cells={"A1": {"value": T, "format": fmt}}) == (T, "hh:mm")


def test_merge_range_time_is_a_time_not_text():
    assert _a1(merge_ranges=[(0, 0, 0, 2, T)]) == (T, "hh:mm:ss")
