"""Behaviours that span the round-2 branches."""

import io

import openpyxl
import pytest

from rustpy_xlsxwriter import Format, write_worksheet

ROWS = [{"a": 1, "b": 2}]


def _sheet(**kwargs):
    buf = io.BytesIO()
    write_worksheet(ROWS, buf, **kwargs)
    buf.seek(0)
    return openpyxl.load_workbook(buf).active


def test_positional_widths_and_formats_take_a_tuple():
    ws = _sheet(column_widths=(10, 20), column_formats=(Format().set_bold(), None))
    assert ws.column_dimensions["B"].width == pytest.approx(20, abs=1)
    assert ws["A2"].font.b and not ws["B2"].font.b


def test_an_overlong_totals_label_is_refused_before_writing():
    with pytest.raises(ValueError, match=r"^totals_label: the label is 40000 characters"):
        _sheet(totals_label="x" * 40000, totals_row={"b": "sum"})
