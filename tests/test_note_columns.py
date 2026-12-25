"""Per-row notes: ``note_columns={column: note_column}`` puts each row's text
from ``note_column`` as a note on ``column``, and leaves the note column out
of the sheet unless ``columns`` names it."""

import io

import openpyxl
import pandas as pd
import pytest
from conftest import pl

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
    [
        lambda: ROWS,
        lambda: pd.DataFrame(ROWS),
        lambda: pl.DataFrame(ROWS),
        lambda: pd.DataFrame(ROWS).astype(object),
    ],
    ids=["records", "pandas", "polars", "pandas-object"],
)
def test_each_row_gets_its_note_and_the_note_column_is_not_written(data):
    sheet = _sheet(data())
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


def test_a_missing_note_column_is_an_error_in_a_dataframe():
    with pytest.raises(ValueError, match="note_columns: 'why' is not in the data"):
        write_worksheet(pl.DataFrame({"price": [1]}), io.BytesIO(), note_columns={"price": "why"})


def test_an_unknown_target_warns():
    with pytest.warns(UserWarning, match="note_columns on sheet 'Sheet1': unknown column 'nope'"):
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


def test_a_key_outside_the_header_still_raises_with_note_columns():
    rows = [{"a": 1, "why": "x"}, {"a": 2, "b": 3, "why": "y"}]
    with pytest.raises(ValueError, match="record 1: no column 'b'"):
        write_worksheet(rows, io.BytesIO(), note_columns={"a": "why"})


def test_a_note_column_the_first_record_leaves_out_is_no_note():
    sheet = _sheet([{"item": "a", "price": 1}, {"item": "b", "price": 2, "why": "rush"}])
    assert [c.value for c in sheet[1]] == ["item", "price"]
    assert sheet.cell(2, 2).comment is None
    assert sheet.cell(3, 2).comment.text == "rush"


@pytest.mark.parametrize("missing", [pd.NA, pd.NaT], ids=["NA", "NaT"])
def test_pandas_missing_markers_are_no_note(missing):
    frame = pd.DataFrame({"price": [1, 2], "why": ["x", missing]}, dtype=object)
    sheet = _sheet(frame)
    assert sheet.cell(2, 1).comment.text == "x"
    assert sheet.cell(3, 1).comment is None


def test_a_categorical_note_column_is_text():
    frame = pl.DataFrame({"price": [1, 2], "why": pl.Series(["a", None], dtype=pl.Categorical)})
    sheet = _sheet(frame)
    assert sheet.cell(2, 1).comment.text == "a"
    assert sheet.cell(3, 1).comment is None


def test_a_non_text_note_column_is_refused_before_any_row():
    frame = pl.DataFrame({"price": [1, 2], "why": [1, 2]})
    with pytest.raises(ValueError, match="'why' must be a text column"):
        _sheet(frame)


def test_an_all_none_note_column_is_no_notes():
    sheet = _sheet(pd.DataFrame({"price": [1, 2], "why": [None, None]}))
    assert [c.value for c in sheet[1]] == ["price"]
    assert sheet.cell(2, 1).comment is None and sheet.cell(3, 1).comment is None


@pytest.mark.parametrize("spec", [{"price": "price"}, {"price": "why", "why": "item"}])
def test_a_note_column_cannot_have_notes_itself(spec):
    with pytest.raises(ValueError, match="holds notes, so it is not written"):
        write_worksheet(ROWS, io.BytesIO(), note_columns=spec)


def test_a_note_column_in_no_record_raises():
    import io

    with pytest.raises(ValueError, match="'whyy' is in no record"):
        write_worksheet([{"a": 1, "why": "x"}], io.BytesIO(), note_columns={"a": "whyy"})


def test_a_number_note_column_is_refused_on_the_fallback_too():
    frame = pl.DataFrame({"a": [1], "n": [5], "o": pl.Series([object()], dtype=pl.Object)})
    with pytest.raises(ValueError, match="must be a text column"):
        write_worksheet(frame, io.BytesIO(), note_columns={"a": "n"})


def test_a_bytes_note_column_is_refused_on_the_pandas_fallback():
    frame = pd.DataFrame(
        {
            "a": [1, 2],
            "n": pd.Series([b"x", b"y"], dtype=object),
            "m": pd.Series([1, "x"], dtype=object),
        }
    )
    with pytest.raises(ValueError, match="must be a text column"):
        write_worksheet(frame, io.BytesIO(), note_columns={"a": "n"})
