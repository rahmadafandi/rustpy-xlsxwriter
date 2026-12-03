import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel


class TestWriteMultiSheet:
    def test_two_sheets_content(self, tmp_path):
        path = str(tmp_path / "multi.xlsx")
        (
            FastExcel(path)
            .sheet("Users", [{"Name": "Alice"}, {"Name": "Bob"}])
            .sheet("Items", [{"SKU": "A1", "Price": 9.99}])
            .save()
        )

        wb = openpyxl.load_workbook(path)
        assert wb.sheetnames == ["Users", "Items"]
        assert wb["Users"].cell(2, 1).value == "Alice"
        assert wb["Users"].cell(3, 1).value == "Bob"
        assert wb["Items"].cell(2, 1).value == "A1"
        assert wb["Items"].cell(2, 2).value == pytest.approx(9.99)
        wb.close()

    def test_many_sheets(self, tmp_path, small_records):
        path = str(tmp_path / "many_sheets.xlsx")
        writer = FastExcel(path)
        for i in range(10):
            writer.sheet(f"Sheet{i}", small_records)
        writer.save()

        wb = openpyxl.load_workbook(path)
        assert len(wb.sheetnames) == 10
        wb.close()

    def test_invalid_sheet_name_raises(self):
        with pytest.raises(ValueError, match=r"Invalid sheet name"):
            (
                FastExcel("unused.xlsx")
                .sheet("Valid", [{"a": 1}])
                .sheet("Invalid*Name", [{"a": 1}])
                .save()
            )

    def test_a_sheet_named_general_keeps_its_options_to_itself(self, tmp_path):
        # write_worksheets reads the key "general" as "every sheet".
        path = str(tmp_path / "general.xlsx")
        (
            FastExcel(path, columns=["a"])
            .sheet("general", [{"a": 1, "b": 2}], column_width=40, cells={"D1": "LEAK"})
            .sheet("Other", [{"a": 1, "b": 2}], columns=["a", "b"])
            .freeze(row=1, sheet="general")
            .save()
        )
        wb = openpyxl.load_workbook(path)
        general, other = wb["general"], wb["Other"]
        # Read the headers first: indexing "D1" creates the cell in openpyxl.
        assert [c.value for c in other[1]] == ["a", "b"]
        assert general["A1"].value == "a" and general["B1"].value is None
        assert general["D1"].value == "LEAK"
        assert general.freeze_panes == "A2"
        assert other["D1"].value is None
        assert other.freeze_panes is None
        assert other.column_dimensions["A"].width != general.column_dimensions["A"].width
        wb.close()

    def test_constructor_columns_reach_a_sheet_named_general(self, tmp_path):
        path = str(tmp_path / "general_cols.xlsx")
        (
            FastExcel(path, columns=["a"])
            .sheet("general", [{"a": 1, "b": 2}], columns=["a", "b"])
            .sheet("Other", [{"a": 1, "b": 2}])
            .save()
        )
        wb = openpyxl.load_workbook(path)
        assert [c.value for c in wb["general"][1]] == ["a", "b"]
        assert [c.value for c in wb["Other"][1]] == ["a"]
        wb.close()


def test_write_worksheets_with_no_sheets_writes_a_blank_workbook():
    import io

    from rustpy_xlsxwriter import write_worksheets

    buf = io.BytesIO()
    write_worksheets([], buf)
    assert openpyxl.load_workbook(buf).sheetnames == ["Sheet1"]
