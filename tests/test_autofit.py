"""``autofit=True`` sizes columns from every row, not just the last one.

In constant-memory mode rust_xlsxwriter keeps only the current row, so its
autofit used to size each column from the last row written. A sheet with
autofit is now buffered, and the widths come from all of its rows.
"""

import io

import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheets

ROWS = [{"long": "x" * 40, "n": 1}] + [{"long": "y", "n": 2}] * 3


def _widths(target):
    target.seek(0)
    ws = openpyxl.load_workbook(target).active
    return {k: v.width for k, v in ws.column_dimensions.items() if v.width}


@pytest.mark.parametrize("kind", ["records", "pandas", "polars"])
def test_widest_value_sets_the_width_on_every_path(kind):
    data = ROWS if kind == "records" else pytest.importorskip(kind).DataFrame(ROWS)
    buf = io.BytesIO()
    FastExcel(buf, autofit=True).sheet("S", data).save()
    assert _widths(buf)["A"] > 40


def test_totals_row_does_not_reset_the_widths():
    buf = io.BytesIO()
    FastExcel(buf, autofit=True).sheet("S", ROWS, totals_row={"n": "sum"}).save()
    assert _widths(buf)["A"] > 40


def test_every_sheet_of_a_multi_sheet_workbook():
    buf = io.BytesIO()
    write_worksheets([("A", ROWS), ("B", ROWS)], buf, autofit=True)
    buf.seek(0)
    wb = openpyxl.load_workbook(buf)
    assert all(wb[name].column_dimensions["A"].width > 40 for name in ("A", "B"))


def test_explicit_width_still_wins():
    buf = io.BytesIO()
    FastExcel(buf, autofit=True).sheet("S", ROWS, column_widths={"long": 12}).save()
    assert _widths(buf)["A"] == pytest.approx(12, abs=1)
