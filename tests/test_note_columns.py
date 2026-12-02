"""Per-row notes: ``note_columns={column: note_column}`` puts each row's text
from ``note_column`` as a note on ``column``, and leaves the note column out
of the sheet unless ``columns`` names it."""

import io

import openpyxl
import pandas as pd
import polars as pl
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet

ROWS = [
    {"item": "a", "price": 10, "why": "list price"},
    {"item": "b", "price": 12, "why": None},
    {"item": "c", "price": 9, "why": ""},
    {"item": "d", "price": 15, "why": "rush order"},
]


def _sheet(data, **kwargs):
    buf = io.BytesIO()
    write_worksheet(data, buf, note_columns={"price": "why"}, **kwargs)
    buf.seek(0)
    return openpyxl.load_workbook(buf).active


@pytest.mark.parametrize(
    "data",
    [ROWS, pd.DataFrame(ROWS), pl.DataFrame(ROWS), pd.DataFrame(ROWS).astype(object)],
    ids=["records", "pandas", "polars", "pandas-object"],
)
def test_each_row_gets_its_note_and_the_note_column_is_not_written(data):
    sheet = _sheet(data)
    assert [c.value for c in sheet[1]] == ["item", "price"]
    notes = [sheet.cell(r, 2).comment for r in range(2, 6)]
    assert [n.text if n else None for n in notes] == ["list price", None, None, "rush order"]


def test_columns_can_keep_the_note_column():
    sheet = _sheet(ROWS, columns=["item", "price", "why"])
    assert [c.value for c in sheet[1]] == ["item", "price", "why"]
    assert sheet["B2"].comment.text == "list price"


def test_records_path_writes_non_text_as_its_str():
    sheet = _sheet([{"price": 1, "why": 42}, {"price": 2, "why": float("nan")}])
    assert sheet["A2"].comment.text == "42"
    assert sheet["A3"].comment is None


def test_a_missing_note_column_is_an_error():
    with pytest.raises(ValueError, match="note_columns: 'why' is not in the data"):
        write_worksheet([{"price": 1}], io.BytesIO(), note_columns={"price": "why"})


def test_an_unknown_target_warns():
    with pytest.warns(UserWarning, match="note_columns: unknown column 'nope'"):
        write_worksheet(ROWS, io.BytesIO(), note_columns={"nope": "why"})


def test_a_dataframe_note_column_must_be_text():
    df = pl.DataFrame({"price": [1], "why": [3]})
    with pytest.raises(ValueError, match="must be a text column"):
        write_worksheet(df, io.BytesIO(), note_columns={"price": "why"})


def test_fast_excel_passes_it_per_sheet():
    buf = io.BytesIO()
    FastExcel(buf).sheet("S", ROWS, note_columns={"price": "why"}).save()
    buf.seek(0)
    assert openpyxl.load_workbook(buf)["S"]["B5"].comment.text == "rush order"
