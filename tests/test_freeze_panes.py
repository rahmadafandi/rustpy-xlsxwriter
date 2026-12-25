import io
import warnings

import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheets


class TestFreezePanesSingleSheet:
    def test_freeze_row(self, tmp_path, small_records):
        path = str(tmp_path / "freeze_row.xlsx")
        FastExcel(path).freeze(row=2).sheet("Sheet1", small_records).save()
        wb = openpyxl.load_workbook(path)
        # set_freeze_panes(2, 0) -> openpyxl cell ref "A3" (row+1 in 1-indexed)
        assert wb.active.freeze_panes == "A3"
        wb.close()

    def test_freeze_col(self, tmp_path, small_records):
        path = str(tmp_path / "freeze_col.xlsx")
        FastExcel(path).freeze(col=1).sheet("Sheet1", small_records).save()
        wb = openpyxl.load_workbook(path)
        assert wb.active.freeze_panes == "B1"
        wb.close()

    def test_freeze_both(self, tmp_path, small_records):
        path = str(tmp_path / "freeze_both.xlsx")
        FastExcel(path).freeze(row=2, col=1).sheet("Sheet1", small_records).save()
        wb = openpyxl.load_workbook(path)
        assert wb.active.freeze_panes == "B3"
        wb.close()

    def test_no_freeze(self, tmp_path, small_records):
        path = str(tmp_path / "no_freeze.xlsx")
        FastExcel(path).sheet("Sheet1", small_records).save()
        wb = openpyxl.load_workbook(path)
        assert wb.active.freeze_panes is None
        wb.close()


class TestFreezePanesMultiSheet:
    def test_general_freeze_applies_to_all(self, tmp_path, small_records):
        path = str(tmp_path / "multi_freeze.xlsx")
        (
            FastExcel(path)
            .freeze(row=1)
            .sheet("Sheet1", small_records)
            .sheet("Sheet2", small_records)
            .save()
        )
        wb = openpyxl.load_workbook(path)
        assert wb["Sheet1"].freeze_panes == "A2"
        assert wb["Sheet2"].freeze_panes == "A2"
        wb.close()

    def test_per_sheet_freeze(self, tmp_path, small_records):
        path = str(tmp_path / "multi_freeze_specific.xlsx")
        (
            FastExcel(path)
            .freeze(row=1, sheet="Sheet1")
            .freeze(row=3, col=2, sheet="Sheet2")
            .sheet("Sheet1", small_records)
            .sheet("Sheet2", small_records)
            .save()
        )
        wb = openpyxl.load_workbook(path)
        assert wb["Sheet1"].freeze_panes == "A2"
        assert wb["Sheet2"].freeze_panes == "C4"
        wb.close()


class TestFreezePanesMerge:
    def test_repeated_workbook_wide_calls_merge(self, tmp_path, small_records):
        path = str(tmp_path / "merge.xlsx")
        FastExcel(path).freeze(row=1).freeze(col=1).sheet("S", small_records).save()
        wb = openpyxl.load_workbook(path)
        assert wb["S"].freeze_panes == "B2"
        wb.close()

    def test_sheet_inherits_the_field_it_leaves_out(self, tmp_path, small_records):
        path = str(tmp_path / "inherit.xlsx")
        (
            FastExcel(path)
            .freeze(row=1)
            .freeze(col=2, sheet="S")
            .sheet("S", small_records)
            .sheet("T", small_records)
            .save()
        )
        wb = openpyxl.load_workbook(path)
        assert wb["S"].freeze_panes == "C2"
        assert wb["T"].freeze_panes == "A2"
        wb.close()

    def test_a_sheet_that_does_not_exist_warns(self, tmp_path, small_records):
        path = str(tmp_path / "typo.xlsx")
        with pytest.warns(UserWarning, match="names no sheet: 'Typo'"):
            FastExcel(path).freeze(row=1, sheet="Typo").sheet("S", small_records).save()
        assert openpyxl.load_workbook(path)["S"].freeze_panes is None


class TestUnknownSheetKeys:
    def test_write_worksheets_warns_for_a_key_that_names_no_sheet(self, small_records):
        with pytest.warns(UserWarning, match="column_width names no sheet: 'Typo'; it is ignored"):
            write_worksheets([("S", small_records)], io.BytesIO(), column_width={"Typo": 10})

    def test_a_case_only_mismatch_says_so(self, small_records):
        with pytest.warns(
            UserWarning, match="freeze_panes names no sheet: 'data'.*did you mean 'Data'"
        ):
            write_worksheets(
                [("Data", small_records)], io.BytesIO(), freeze_panes={"data": {"row": 1}}
            )

    def test_a_key_that_is_not_a_str_warns(self, small_records):
        """``1`` prints as sheet ``"1"`` but never matches it."""
        with pytest.warns(UserWarning, match="column_width has a key that is not a str: 1;"):
            write_worksheets([("1", small_records)], io.BytesIO(), column_width={1: 30})

    def test_a_freeze_panes_key_that_is_not_a_str_warns(self, small_records):
        """The same as every other per-sheet option, not a bare TypeError."""
        path = io.BytesIO()
        with pytest.warns(UserWarning, match="freeze_panes has a key that is not a str: 1;"):
            write_worksheets([("1", small_records)], path, freeze_panes={1: {"row": 1}})
        assert openpyxl.load_workbook(path)["1"].freeze_panes is None

    def test_a_freeze_pane_field_that_is_not_a_str_names_the_option(self, small_records):
        with pytest.raises(ValueError, match=r"freeze_panes\['S'\]: unknown key '1'"):
            write_worksheets([("S", small_records)], io.BytesIO(), freeze_panes={"S": {1: 1}})

    def test_general_and_real_sheets_do_not_warn(self, small_records):
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            write_worksheets(
                [("S", small_records), ("T", small_records)],
                io.BytesIO(),
                column_width={"general": 5, "S": 8},
                freeze_panes={"general": {"row": 1}, "T": {"col": 1}},
            )
            # FastExcel passes every per-sheet option with an entry per sheet.
            FastExcel(io.BytesIO()).sheet("S", small_records, column_width=4).sheet(
                "T", small_records
            ).freeze(row=1).save()


class TestFreezePanesValidation:
    def test_out_of_range_col_raises_instead_of_wrapping(self, tmp_path, small_records):
        # 65538 used to wrap through u16 to 2 and freeze at column C.
        with pytest.raises(ValueError, match=r"freeze_panes\['.*'\]: 'col' is out of range"):
            FastExcel(str(tmp_path / "f.xlsx")).freeze(col=65538).sheet("S", small_records).save()

    def test_negative_row_raises(self, tmp_path, small_records):
        with pytest.raises(ValueError, match=r"freeze_panes\['S'\]: 'row' is out of range"):
            write_worksheets(
                [("S", small_records)], str(tmp_path / "f.xlsx"), freeze_panes={"S": {"row": -1}}
            )

    def test_unknown_key_raises(self, tmp_path, small_records):
        with pytest.raises(ValueError, match="unknown key 'rows'"):
            write_worksheets(
                [("S", small_records)], str(tmp_path / "f.xlsx"), freeze_panes={"S": {"rows": 1}}
            )

    def test_non_dict_value_raises(self, tmp_path, small_records):
        with pytest.raises(ValueError, match="must be a dict"):
            write_worksheets(
                [("S", small_records)], str(tmp_path / "f.xlsx"), freeze_panes={"S": 1}
            )


def test_none_for_a_sheet_means_no_pane():
    buf = io.BytesIO()
    write_worksheets(
        [("A", [{"x": 1}]), ("B", [{"x": 2}])],
        buf,
        freeze_panes={"general": {"row": 1}, "B": None},
    )
    buf.seek(0)
    wb = openpyxl.load_workbook(buf)
    assert [ws.freeze_panes for ws in wb] == ["A2", None]
