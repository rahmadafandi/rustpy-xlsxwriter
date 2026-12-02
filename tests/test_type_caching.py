"""Type-cache edge cases shared by the Excel and CSV Records paths.

The first-row type cache must not mis-handle a Python ``bool`` that lands in a
column whose first row was a plain ``int`` (bool is a subclass of int). Excel
and CSV must agree: a bool is always written as a boolean, never as a number.
"""

import openpyxl

from rustpy_xlsxwriter import FastExcel


class TestBoolInIntColumn:
    def test_excel_writes_bool_as_boolean(self, tmp_path):
        # Column starts int (caches ColType::Int), then a bool appears.
        records = [{"x": 1}, {"x": True}, {"x": 2}]
        path = str(tmp_path / "bool_int.xlsx")
        FastExcel(path).sheet("Sheet1", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        # Row 3 (cell 3,1) is the bool. It must be a real boolean True,
        # not the number 1.
        cell = ws.cell(3, 1).value
        assert cell is True
        assert isinstance(cell, bool)
        wb.close()

    def test_csv_writes_bool_as_boolean(self, tmp_path):
        records = [{"x": 1}, {"x": True}, {"x": 2}]
        path = str(tmp_path / "bool_int.csv")
        FastExcel(path).sheet("Sheet1", records).save()

        content = open(path, encoding="utf-8").read()
        # Header + three rows; the bool row is "true", not "1".
        assert content == "x\n1\ntrue\n2\n"


def _formats(data):
    import io

    from rustpy_xlsxwriter import write_worksheet

    buf = io.BytesIO()
    write_worksheet(data, buf)
    buf.seek(0)
    ws = openpyxl.load_workbook(buf).active
    return [(c.value, c.number_format) for (c,) in ws.iter_rows(min_row=2)]


def test_numbers_beside_a_datetime_keep_general():
    """The datetime column format used to show 5 as 1900-01-05."""
    import datetime as dt

    import pandas as pd

    values = [5, dt.datetime(2024, 1, 2), 7, 1.5, dt.datetime(2024, 1, 3), 9]
    # Records, and a pandas object column, which cannot go to Arrow.
    for data in ([{"v": v} for v in values], pd.DataFrame({"v": values})):
        cells = _formats(data)
        assert [f for v, f in cells if not isinstance(v, dt.datetime)] == ["General"] * 4
        assert [f for v, f in cells if isinstance(v, dt.datetime)] == ["yyyy-mm-ddThh:mm:ss"] * 2
    # Datetime first, so the column format is set before any number.
    cells = _formats([{"v": v} for v in values[1:]])
    assert [f for v, f in cells if not isinstance(v, dt.datetime)] == ["General"] * 3


def test_a_datetime_column_keeps_its_format():
    import datetime as dt

    cells = _formats([{"v": dt.datetime(2024, 1, 2)}, {"v": None}, {"v": dt.date(2024, 1, 3)}])
    assert [f for v, f in cells if v is not None] == ["yyyy-mm-ddThh:mm:ss"] * 2
