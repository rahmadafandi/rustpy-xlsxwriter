"""A datetime column's format is set on the column, so an unformatted cell the
sheet writes outside the data (a header, a `cells` value, a merge value)
inherited it: 42 showed as 1900-02-11."""

import datetime

import openpyxl
import pytest

from rustpy_xlsxwriter import write_worksheet

ROWS = [
    {"a": 1, "b": datetime.datetime(2024, 1, 2)},
    {"a": 2, "b": None},
    {"a": 3, "b": datetime.datetime(2024, 1, 3)},
]
DATE = "yyyy-mm-ddThh:mm:ss"


def _data(kind):
    if kind == "records":
        return ROWS
    if kind == "pandas":
        return pytest.importorskip("pandas").DataFrame(ROWS)
    return pytest.importorskip("polars").DataFrame(ROWS)


@pytest.mark.parametrize("kind", ["records", "pandas", "polars"])
@pytest.mark.parametrize("buffered", [False, True])
def test_cells_and_header_above_a_date_column_stay_general(tmp_path, kind, buffered):
    path = tmp_path / "out.xlsx"
    write_worksheet(
        _data(kind),
        str(path),
        header_row=2,
        autofit=buffered,
        cells={"B1": 42},
        merge_ranges=[(1, 1, 1, 2, 7)],
        totals_row={"b": "max"},
    )
    ws = openpyxl.load_workbook(path).active
    assert (ws["B1"].value, ws["B1"].number_format) == (42, "General")
    assert (ws["B2"].value, ws["B2"].number_format) == (7, "General")
    assert ws["B3"].number_format == "General"
    assert ws["B4"].number_format == DATE
    assert ws["B6"].number_format == DATE
    # The totals cell still shows a date.
    assert ws["B7"].number_format == DATE


@pytest.mark.parametrize("kind", ["records", "pandas", "polars"])
def test_a_cell_below_a_date_column_stays_general(tmp_path, kind):
    path = tmp_path / "out.xlsx"
    write_worksheet(_data(kind), str(path), cells={"B6": 42, "B7": "=1+1"})
    ws = openpyxl.load_workbook(path).active
    assert ws["B1"].number_format == "General"
    assert ws["B6"].number_format == "General"
    assert ws["B7"].number_format == "General"
    assert ws["B2"].number_format == DATE


@pytest.mark.parametrize("kind", ["records", "pandas", "polars"])
@pytest.mark.parametrize("buffered", [False, True])
def test_an_index_date_column_header_stays_bold(tmp_path, kind, buffered):
    path = tmp_path / "out.xlsx"
    write_worksheet(_data(kind), str(path), index_columns=["b"], dedupe_strings=buffered)
    ws = openpyxl.load_workbook(path).active
    assert ws["B1"].number_format == "General"
    assert ws["B1"].font.b
    assert ws["B2"].number_format == DATE
    assert ws["B2"].font.b


def test_column_formats_still_reach_the_header_and_cells(tmp_path):
    """A format from column_formats is meant for the whole column."""
    from rustpy_xlsxwriter import Format

    path = tmp_path / "out.xlsx"
    write_worksheet(
        ROWS,
        str(path),
        autofit=True,
        column_formats={"b": Format().set_num_format("yyyy")},
        cells={"B6": 42},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["B6"].number_format == "yyyy"
