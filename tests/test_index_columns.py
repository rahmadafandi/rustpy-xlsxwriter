"""``index_columns`` names no column: a warning, as ``column_formats`` gives."""

import io
import warnings

import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets


def test_unknown_name_warns():
    with pytest.warns(UserWarning, match="^index_columns: unknown column 'nope', skipped$"):
        write_worksheet([{"a": 1}], io.BytesIO(), index_columns=["a", "nope"])


def test_workbook_wide_warns_only_for_a_name_no_sheet_has():
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        write_worksheets(
            [("A", [{"a": 1}]), ("B", [{"b": 1}])], io.BytesIO(), index_columns=["a", "b", "z"]
        )
    assert [str(w.message) for w in caught] == ["index_columns: no sheet has a column 'z', skipped"]


def test_builder_warns_too():
    with pytest.warns(UserWarning, match="no sheet has a column 'z'"):
        FastExcel(io.BytesIO()).format(index_columns=["z"]).sheet("S", [{"a": 1}]).save()
