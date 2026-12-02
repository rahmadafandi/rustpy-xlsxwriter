"""``cells``: single cells outside the data block, keyed by A1 reference."""

import datetime
import io

import openpyxl
import pandas as pd
import pytest

from rustpy_xlsxwriter import FastExcel, Format, write_worksheet

ROWS = [{"a": 1, "b": 2}, {"a": 3, "b": 4}]


def _write(data=ROWS, **kwargs):
    buf = io.BytesIO()
    write_worksheet(data, buf, **kwargs)
    buf.seek(0)
    return buf


def _sheet(**kwargs):
    return openpyxl.load_workbook(_write(**kwargs)).active


def test_values_of_each_type_above_the_header():
    sheet = _sheet(
        header_row=2,
        cells={
            "A1": "Report",
            "B1": 3.5,
            "C1": True,
            "D1": datetime.date(2026, 12, 2),
            "E1": datetime.datetime(2026, 12, 2, 8, 30),
            "A2": "=not a formula",
        },
    )
    assert [c.value for c in sheet[1]] == [
        "Report",
        3.5,
        True,
        datetime.datetime(2026, 12, 2),
        datetime.datetime(2026, 12, 2, 8, 30),
    ]
    assert sheet["A2"].value == "=not a formula"
    assert sheet["A2"].data_type == "s"
    assert [c.value for c in sheet[3]][:2] == ["a", "b"]


def test_dict_form_takes_format_note_and_formula():
    sheet = _sheet(
        header_row=1,
        cells={
            "A1": {"value": "Title", "format": Format().set_bold(), "note": "why"},
            "D3": {"formula": "=SUM(B3:B4)"},
        },
    )
    assert sheet["A1"].font.b
    assert sheet["A1"].comment.text == "why"
    assert sheet["D3"].value == "=SUM(B3:B4)"


def test_a_cell_below_the_header_is_kept_and_buffers_the_sheet():
    """Constant-memory mode would drop it, so the sheet is written buffered."""
    sheet = _sheet(cells={"A10": "Signed", "D2": "beside the data"})
    assert sheet["A10"].value == "Signed"
    assert sheet["D2"].value == "beside the data"
    assert sheet["A2"].value == 1


def test_cells_and_merges_above_the_header_both_survive_constant_memory():
    sheet = _sheet(
        header_row=2,
        merge_ranges=[(1, 0, 1, 1, "merged"), (0, 2, 0, 3, "top")],
        cells={"A1": "title", "C2": "beside"},
    )
    assert [c.value for c in sheet[1]][:3] == ["title", None, "top"]
    assert sheet["A2"].value == "merged"
    assert sheet["C2"].value == "beside"


def test_works_on_a_dataframe():
    sheet = _sheet(data=pd.DataFrame(ROWS), header_row=1, cells={"A1": "From pandas"})
    assert sheet["A1"].value == "From pandas"
    assert sheet["A3"].value == 1


@pytest.mark.parametrize(
    "cells, match",
    [
        ({"a1": 1}, "not an A1 reference"),
        ({"A0": 1}, "not an A1 reference"),
        ({"XFE1": 1}, "not an A1 reference"),
        ({"A1": {"valeu": 1}}, "unknown key 'valeu'"),
        ({"A1": {"value": 1, "formula": "=1"}}, "not both"),
        ({"A1": [1]}, "takes text, RichText, a number"),
    ],
)
def test_bad_input_is_refused(cells, match):
    with pytest.raises(ValueError, match=match):
        _write(cells=cells)


def test_fast_excel_passes_it_per_sheet():
    buf = io.BytesIO()
    FastExcel(buf).sheet("S", ROWS, header_row=1, cells={"A1": "Hi"}).save()
    buf.seek(0)
    assert openpyxl.load_workbook(buf)["S"]["A1"].value == "Hi"
