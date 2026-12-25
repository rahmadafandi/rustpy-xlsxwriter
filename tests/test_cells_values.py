"""Values outside the data, and record values, refused with where they were
given instead of written wrong or refused late without a location."""

import numpy as np
import pytest

from rustpy_xlsxwriter import RichText, write_worksheet

ROWS = [{"a": 1}]
BIG = "x" * 40_000


def test_cells_formula_is_checked(tmp_path):
    with pytest.raises(ValueError, match=r"cells: 'C1': the formula looks malformed"):
        write_worksheet(ROWS, str(tmp_path / "b.xlsx"), cells={"C1": {"formula": "=SUM("}})


@pytest.mark.parametrize(
    "value",
    [[1, 2], (1, 2), {"x": 1}, {1, 2}, np.array([1.5]), np.array([1, 2])],
    ids=["list", "tuple", "dict", "set", "array1", "array2"],
)
def test_a_nested_record_value_is_refused_with_its_location(tmp_path, value):
    with pytest.raises(ValueError, match=r"record 1, key 'b': .* cannot be written"):
        write_worksheet([{"b": 1}, {"b": value}], str(tmp_path / "b.xlsx"))


@pytest.mark.parametrize(
    ("kwargs", "where"),
    [
        ({"cells": {"C1": BIG}}, r"cells: 'C1'"),
        ({"cells": {"A5": BIG}}, r"cells: 'A5'"),
        ({"cells": {"C1": {"value": 1, "note": BIG}}}, r"cells: 'C1': note"),
        ({"cells": {"C1": RichText(BIG)}}, r"cells: 'C1'"),
        ({"header_row": 2, "merge_ranges": [(0, 0, 0, 2, BIG)]}, r"merge range \(0, 0, 0, 2\)"),
    ],
)
def test_a_long_string_outside_the_data_is_refused_with_its_location(tmp_path, kwargs, where):
    with pytest.raises(ValueError, match=f"{where}: a string of 40000 characters"):
        write_worksheet(ROWS, str(tmp_path / "b.xlsx"), **kwargs)


def test_a_long_header_names_its_column(tmp_path):
    with pytest.raises(ValueError, match="the header of column B: a string of 40000 characters"):
        write_worksheet([{"a": 1, BIG: 2}], str(tmp_path / "b.xlsx"))


def test_a_record_that_is_not_a_dict_names_its_index(tmp_path):
    with pytest.raises(
        TypeError, match="record 2: items in records must be dictionaries, not list"
    ):
        write_worksheet([{"a": 1}, {"a": 2}, [1]], str(tmp_path / "b.xlsx"))


def test_a_record_key_that_is_not_a_str_names_its_index(tmp_path):
    with pytest.raises(TypeError, match="record 1: keys must be strings, not 1"):
        write_worksheet([{"a": 1}, {1: 2}], str(tmp_path / "b.xlsx"))


def test_an_xlsm_target_without_a_vba_project_is_refused(tmp_path):
    from rustpy_xlsxwriter import write_worksheets

    target = tmp_path / "out.xlsm"
    with pytest.raises(ValueError, match=r"ends in \.xlsm.*no vba_project"):
        write_worksheet(ROWS, str(target))
    with pytest.raises(ValueError, match=r"ends in \.xlsm.*no vba_project"):
        write_worksheets([("S", ROWS)], target)
    assert not target.exists()


def test_empty_columns_is_refused(tmp_path):
    from rustpy_xlsxwriter import write_worksheets

    with pytest.raises(ValueError, match="^columns: the list is empty"):
        write_worksheet(ROWS, str(tmp_path / "b.xlsx"), columns=[])
    with pytest.raises(ValueError, match="^columns on sheet 'S': the list is empty"):
        write_worksheets([("S", ROWS)], str(tmp_path / "b.xlsx"), columns={"S": []})
