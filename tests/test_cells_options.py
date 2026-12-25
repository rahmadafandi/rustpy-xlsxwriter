"""Option values that used to be taken wrongly: a bool as a number, a column
index that wrapped, a key or value of the wrong type with no option named."""

import openpyxl
import pytest

from rustpy_xlsxwriter import Format, write_worksheet, write_worksheets

ROWS = [{"a": 1, "b": 2}]


def test_column_widths_list_past_65536_does_not_wrap(tmp_path):
    path = tmp_path / "w.xlsx"
    with pytest.warns(UserWarning, match="out of range"):
        write_worksheet(ROWS, str(path), column_widths=[None] * 65536 + [77.0, 88.0])
    ws = openpyxl.load_workbook(path).active
    assert ws.column_dimensions["A"].width < 70
    assert ws.column_dimensions["B"].width < 70


@pytest.mark.parametrize(
    "kwargs",
    [
        {"freeze_row": True},
        {"freeze_col": True},
        {"header_row": True},
        {"column_width": True},
    ],
)
def test_write_worksheet_refuses_a_bool_number(tmp_path, kwargs):
    (name,) = kwargs
    with pytest.raises(ValueError, match=f"'{name}' has the wrong type: expected a number"):
        write_worksheet(ROWS, str(tmp_path / "b.xlsx"), **kwargs)


@pytest.mark.parametrize("spec", [{"a": True}, [True]])
def test_column_widths_refuse_a_bool(tmp_path, spec):
    with pytest.raises(
        ValueError, match=r"column_widths\[.*has the wrong type: expected a number, not bool"
    ):
        write_worksheet(ROWS, str(tmp_path / "b.xlsx"), column_widths=spec)


@pytest.mark.parametrize("option", ["header_row", "column_width"])
def test_write_worksheets_refuses_a_bool_number(tmp_path, option):
    with pytest.raises(ValueError, match=f"sheet 'S': '{option}' has the wrong type"):
        write_worksheets([("S", ROWS)], str(tmp_path / "b.xlsx"), **{option: {"S": True}})


@pytest.mark.parametrize(
    "method",
    [
        "set_font_size",
        "set_rotation",
        "set_indent",
        "set_font_family",
        "set_font_charset",
        "set_reading_direction",
        "set_num_format_index",
    ],
)
def test_format_number_setters_refuse_a_bool(method):
    with pytest.raises(TypeError, match="expected a number, not bool"):
        getattr(Format(), method)(True)


@pytest.mark.parametrize(
    ("option", "spec"),
    [
        ("column_widths", {0: 10}),
        ("column_formats", {0: Format()}),
        ("url_columns", {0: "a"}),
    ],
)
def test_int_keys_name_the_option(tmp_path, option, spec):
    with pytest.raises(ValueError, match=f"{option}: keys must be strings, not 0"):
        write_worksheet(ROWS, str(tmp_path / "b.xlsx"), **{option: spec})


@pytest.mark.parametrize("option", ["header_format", "totals_format"])
def test_write_worksheets_format_of_the_wrong_type_names_option_and_sheet(tmp_path, option):
    with pytest.raises(ValueError, match=f"sheet 'S': '{option}' has the wrong type"):
        write_worksheets(
            [("S", ROWS)],
            str(tmp_path / "b.xlsx"),
            totals_row={"S": {"a": "sum"}},
            **{option: {"S": "bold"}},
        )
