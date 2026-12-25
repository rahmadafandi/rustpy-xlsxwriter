"""``cells``: single cells outside the data block, keyed by A1 reference."""

import datetime
import io

import openpyxl
import pandas as pd
import pytest
from conftest import load_sheet

from rustpy_xlsxwriter import FastExcel, Format, write_worksheet

ROWS = [{"a": 1, "b": 2}, {"a": 3, "b": 4}]


def _write(data=ROWS, **kwargs):
    buf = io.BytesIO()
    write_worksheet(data, buf, **kwargs)
    buf.seek(0)
    return buf


def _sheet(**kwargs):
    return load_sheet(_write(**kwargs))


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


@pytest.mark.parametrize("at", ["A2", "B2", "A1"])
def test_a_cell_inside_a_merge_raises(at):
    """The merge covers it, so it would be written where nobody can see it."""
    with pytest.raises(ValueError, match=f"cells: '{at}' is inside the merged range A1:B2"):
        _write(header_row=3, merge_ranges=[(0, 0, 1, 1, "merged")], cells={at: "hidden"})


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


def test_an_int_past_two_to_the_53_is_text_with_a_warning():
    with pytest.warns(UserWarning, match="'D1' is an integer beyond 2\\^53"):
        buf = _write(cells={"D1": 2**60 + 1, "E1": 2**53})
    sheet = openpyxl.load_workbook(buf).active
    assert sheet["D1"].value == str(2**60 + 1)
    assert sheet["E1"].value == 2**53


def test_nan_and_inf_follow_na_rep_and_inf_value():
    sheet = openpyxl.load_workbook(
        _write(cells={"D1": float("nan"), "E1": float("inf")}, na_rep="n/a", inf_value="big")
    ).active
    assert [sheet["D1"].value, sheet["E1"].value] == ["n/a", "big"]
    sheet = openpyxl.load_workbook(_write(cells={"D1": float("nan")})).active
    assert sheet["D1"].value is None


def test_a_numpy_int_past_two_to_the_53_is_text_too():
    import numpy as np

    with pytest.warns(UserWarning, match="'D1' is an integer beyond 2\\^53"):
        buf = _write(cells={"D1": np.int64(2**60 + 1), "E1": np.int64(7)})
    sheet = openpyxl.load_workbook(buf).active
    assert [sheet["D1"].value, sheet["E1"].value] == [str(2**60 + 1), 7]


def test_a_cell_on_a_header_cell_is_refused():
    with pytest.raises(ValueError, match="'A1' is the header cell of column 'a'"):
        _write(cells={"A1": "Title"})
    sheet = openpyxl.load_workbook(_write(cells={"C1": "beside"})).active
    assert [c.value for c in sheet[1]] == ["a", "b", "beside"]


@pytest.mark.parametrize("ref", ["A3", "B2", "B4"])
def test_a_cell_on_the_data_or_its_totals_is_refused(ref):
    with pytest.raises(ValueError, match=f"'{ref}' is inside the data"):
        _write(cells={ref: "Signed"}, totals_row={"b": "sum"})


def test_cells_beside_and_below_the_data_are_fine():
    sheet = openpyxl.load_workbook(_write(cells={"C3": "x", "A6": "Signed"})).active
    assert sheet["C3"].value == "x" and sheet["A6"].value == "Signed"
    assert [sheet["A2"].value, sheet["A3"].value] == [1, 3]


def test_a_numpy_bool_is_a_bool():
    import numpy as np

    sheet = openpyxl.load_workbook(_write(cells={"D1": np.True_})).active
    assert sheet["D1"].value is True


def test_nat_is_blank():
    sheet = openpyxl.load_workbook(_write(cells={"D1": pd.NaT, "E1": pd.NA})).active
    assert sheet["D1"].value is None and sheet["E1"].value is None


def test_a_numpy_datetime64_is_a_datetime_in_cells_and_merges():
    """``cells`` refused it, and a merge wrote it as the text '2024-01-02'."""
    import numpy as np

    sheet = _sheet(
        header_row=2,
        cells={"D1": np.datetime64("2024-01-02T03:04"), "E1": np.datetime64("NaT", "ns")},
        merge_ranges=[(0, 0, 0, 1, np.datetime64("2024-01-02"))],
    )
    assert sheet["D1"].value == datetime.datetime(2024, 1, 2, 3, 4)
    assert sheet["A1"].value == datetime.datetime(2024, 1, 2)
    assert sheet["E1"].value is None


def test_a_numpy_datetime64_nat_in_picoseconds_is_blank():
    """The year check raised OverflowError for ps, fs and as units."""
    import numpy as np

    sheet = _sheet(header_row=2, cells={"D1": np.datetime64("NaT", "ps")})
    assert sheet["D1"].value is None


def test_cells_refuse_numpy_complex_and_duration():
    np = pytest.importorskip("numpy")
    for value in (np.complex128(1 + 2j), np.timedelta64(5, "ns")):
        with pytest.raises(ValueError, match="takes text"):
            write_worksheet([{"a": 1}], io.BytesIO(), cells={"C1": value})


def test_merge_writes_numpy_complex_as_text():
    np = pytest.importorskip("numpy")
    buf = io.BytesIO()
    write_worksheet(
        [{"a": 1}], buf, header_row=1, merge_ranges=[(0, 0, 0, 1, np.complex128(1 + 2j))]
    )
    assert openpyxl.load_workbook(buf).active["A1"].value == "(1+2j)"
