import io
import os
import zipfile
from datetime import date, datetime, timedelta

import openpyxl
import pytest
from conftest import sheet_values

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets


class TestWriteSingleSheet:
    def test_basic_write_and_read_back(self, tmp_path):
        records = [
            {"Name": "Alice", "Age": 30, "Score": 95.5},
            {"Name": "Bob", "Age": 25, "Score": 88.0},
        ]
        path = str(tmp_path / "basic.xlsx")
        FastExcel(path).sheet("Data", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.title == "Data"
        assert [ws.cell(1, c).value for c in range(1, 4)] == ["Name", "Age", "Score"]
        assert ws.cell(2, 1).value == "Alice"
        assert ws.cell(2, 2).value == 30
        assert ws.cell(2, 3).value == 95.5
        assert ws.cell(3, 1).value == "Bob"
        assert ws.cell(3, 2).value == 25
        assert ws.cell(3, 3).value == 88.0
        wb.close()

    def test_none_values(self, tmp_path):
        records = [{"A": "hello", "B": None}, {"A": None, "B": "world"}]
        path = str(tmp_path / "nones.xlsx")
        FastExcel(path).sheet("Sheet1", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(2, 2).value is None or ws.cell(2, 2).value == ""
        wb.close()

    def test_boolean_values(self, tmp_path):
        """Booleans should be written as Excel booleans, not integers."""
        records = [{"flag": True}, {"flag": False}]
        path = str(tmp_path / "bools.xlsx")
        FastExcel(path).sheet("Sheet1", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(2, 1).value is True
        assert ws.cell(3, 1).value is False
        assert isinstance(ws.cell(2, 1).value, bool)
        assert isinstance(ws.cell(3, 1).value, bool)
        wb.close()

    def test_mixed_types(self, tmp_path):
        records = [
            {
                "str": "hello",
                "int": 42,
                "float": 3.14,
                "bool": True,
                "none": None,
            }
        ]
        path = str(tmp_path / "mixed.xlsx")
        FastExcel(path).sheet("Sheet1", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(2, 1).value == "hello"
        assert ws.cell(2, 2).value == 42
        assert ws.cell(2, 3).value == pytest.approx(3.14)
        assert ws.cell(2, 4).value is True
        wb.close()

    def test_datetime_values(self, tmp_path):
        dt = datetime(2024, 6, 15, 10, 30, 45)
        records = [{"ts": dt}]
        path = str(tmp_path / "datetime.xlsx")
        FastExcel(path).sheet("Sheet1", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        cell_val = ws.cell(2, 1).value
        assert isinstance(cell_val, datetime)
        assert cell_val.year == 2024
        assert cell_val.month == 6
        assert cell_val.day == 15
        assert cell_val.hour == 10
        assert cell_val.minute == 30
        assert cell_val.second == 45
        wb.close()

    def test_date_values(self, tmp_path):
        """date objects should be written as Excel dates."""
        d = date(2024, 3, 20)
        records = [{"d": d}]
        path = str(tmp_path / "date.xlsx")
        FastExcel(path).sheet("Sheet1", records).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        cell_val = ws.cell(2, 1).value
        assert isinstance(cell_val, datetime)
        assert cell_val.year == 2024
        assert cell_val.month == 3
        assert cell_val.day == 20
        wb.close()

    def test_empty_records(self, tmp_path):
        path = str(tmp_path / "empty.xlsx")
        FastExcel(path).sheet("Sheet1", []).save()
        assert openpyxl.load_workbook(path).sheetnames == ["Sheet1"]
        assert sheet_values(path) == []

    def test_generator_input(self, tmp_path):
        """Generators should work for memory-efficient streaming."""

        def gen():
            for i in range(100):
                yield {"id": i, "value": f"row_{i}"}

        path = str(tmp_path / "generator.xlsx")
        FastExcel(path).sheet("Data", gen()).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(1, 1).value == "id"
        assert ws.cell(1, 2).value == "value"
        assert ws.cell(2, 1).value == 0
        assert ws.cell(2, 2).value == "row_0"
        assert ws.cell(101, 1).value == 99
        wb.close()

    def test_invalid_sheet_name_raises(self):
        with pytest.raises(ValueError, match=r"Invalid sheet name"):
            FastExcel("unused.xlsx").sheet("Test[]", [{"a": 1}]).save()

    def test_no_sheets_raises(self):
        with pytest.raises(ValueError, match=r"No sheets added"):
            FastExcel("unused.xlsx").save()

    def test_context_manager(self, tmp_path):
        """FastExcel should support 'with' statement for auto-save."""
        path = str(tmp_path / "ctx.xlsx")
        with FastExcel(path) as f:
            f.sheet("Sheet1", [{"Name": "Alice"}])

        wb = openpyxl.load_workbook(path)
        assert wb.active.cell(2, 1).value == "Alice"
        wb.close()

    def test_context_manager_no_save_on_exception(self, tmp_path):
        """Context manager should NOT save if an exception occurred."""
        path = str(tmp_path / "ctx_err.xlsx")
        with pytest.raises(RuntimeError):
            with FastExcel(path) as f:
                f.sheet("Sheet1", [{"A": 1}])
                raise RuntimeError("abort")

        assert not os.path.exists(path)

    def test_context_manager_does_not_save_twice(self, tmp_path):
        """A save() in the block used to be followed by a second save on exit,
        which re-read a spent generator and wrote only the header."""
        path = str(tmp_path / "ctx_saved.xlsx")
        with FastExcel(path) as f:
            f.sheet("Sheet1", (row for row in [{"A": 1}, {"A": 2}]))
            f.save()

        wb = openpyxl.load_workbook(path)
        assert [c.value for c in wb.active["A"]] == ["A", 1, 2]
        wb.close()

    def test_context_manager_warns_about_a_sheet_added_after_save(self, tmp_path):
        path = str(tmp_path / "ctx_resave.xlsx")
        with pytest.warns(UserWarning, match="changed after save"):
            with FastExcel(path) as f:
                f.sheet("One", [{"A": 1}])
                f.save()
                f.sheet("Two", [{"B": 2}])

        wb = openpyxl.load_workbook(path)
        assert wb.sheetnames == ["One"]
        wb.close()

    def test_autofit_disabled(self, tmp_path):
        """autofit=False should still produce a valid file."""
        path = str(tmp_path / "no_autofit.xlsx")
        FastExcel(path, autofit=False).sheet("Sheet1", [{"Col": "data"}]).save()

        wb = openpyxl.load_workbook(path)
        assert wb.active.cell(2, 1).value == "data"
        wb.close()

    @pytest.mark.parametrize(
        "kwargs, expect_cols",
        [({}, False), ({"autofit": True}, True), ({"autofit": False}, False)],
    )
    def test_autofit_is_off_unless_asked_for(self, tmp_path, kwargs, expect_cols):
        """The default flipped to False in 0.8.0.

        Read from the sheet XML rather than through openpyxl: autofit writes a
        `<cols>` element with computed widths, and its absence is the only
        direct evidence that nothing sized the columns. A silent revert of the
        default would not break any other test, because a file with autofitted
        columns is still a perfectly valid file.
        """
        path = str(tmp_path / f"autofit_{expect_cols}.xlsx")
        FastExcel(path, **kwargs).sheet(
            "Sheet1", [{"Col": "a value wide enough to resize the column"}]
        ).save()

        with zipfile.ZipFile(path) as zf:
            sheet = zf.read("xl/worksheets/sheet1.xml").decode()
        assert ("<cols>" in sheet) is expect_cols


@pytest.mark.parametrize("output_format", ["xlsx", "csv"])
def test_a_change_after_save_in_a_with_block_does_not_write_a_buffer_twice(output_format):
    buf = io.BytesIO()
    with pytest.warns(UserWarning, match="change is not in the output"):
        with FastExcel(buf, output_format=output_format) as fx:
            fx.sheet("S", [{"x": 1}, {"x": 2}]).save()
            size = len(buf.getvalue())
            fx.format(float_format="0.00")
    assert len(buf.getvalue()) == size


def test_a_change_after_save_in_a_with_block_is_not_saved_on_exit(tmp_path):
    path = tmp_path / "f.xlsx"
    with pytest.warns(UserWarning, match="changed after save"):
        with FastExcel(str(path)) as fx:
            fx.sheet("S", [{"a": 1}, {"a": 2}]).save()
            fx.freeze(row=1)
    ws = openpyxl.load_workbook(path).active
    assert ws.freeze_panes is None and ws["A3"].value == 2


def test_a_second_save_after_one_that_consumed_an_iterator_refuses(tmp_path):
    path = tmp_path / "f.xlsx"
    fx = FastExcel(str(path)).sheet("S", iter([{"a": 1}, {"a": 2}]))
    fx.save()
    with pytest.raises(RuntimeError, match="iterator"):
        fx.freeze(row=1).save()
    assert openpyxl.load_workbook(path).active["A3"].value == 2


def test_a_second_save_after_one_that_consumed_an_arrow_stream_refuses(tmp_path):
    """Not an ``Iterator``, yet the reader behind it is used up by the first save."""
    pa = pytest.importorskip("pyarrow")
    table = pa.table({"a": [1, 2]})

    class OneShot:
        def __init__(self):
            self.reader = pa.RecordBatchReader.from_batches(table.schema, table.to_batches())

        def __arrow_c_stream__(self, requested_schema=None):
            return self.reader.__arrow_c_stream__(requested_schema)

    path = tmp_path / "f.xlsx"
    fx = FastExcel(str(path)).sheet("S", OneShot())
    fx.save()
    with pytest.raises(RuntimeError, match="Arrow stream"):
        fx.save()
    assert openpyxl.load_workbook(path).active["A3"].value == 2
    # A table or record batch exports afresh, so it may be saved twice.
    for data in (table, table.to_batches()[0]):
        fx = FastExcel(str(path)).sheet("S", data)
        fx.save()
        fx.save()


@pytest.mark.parametrize("suffix", ["xlsx", "csv"])
def test_a_save_that_failed_part_way_through_a_generator_is_not_retried(tmp_path, suffix):
    path = tmp_path / f"f.{suffix}"
    rows = ({"x": v} for v in [1, 2, timedelta(1), 4, 5])
    with pytest.warns(UserWarning, match="that save failed"):
        with FastExcel(str(path)) as fx:
            fx.sheet("S", rows)
            with pytest.raises(ValueError):
                fx.save()
    assert not path.exists()
    with pytest.raises(RuntimeError, match="iterator"):
        fx.save()


# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------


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


# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------


class TestWriteWorksheet:
    def test_write_to_file(self, tmp_path):
        path = str(tmp_path / "functional.xlsx")
        records = [{"X": 1, "Y": 2}, {"X": 3, "Y": 4}]
        write_worksheet(records, path, sheet_name="Data")

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.title == "Data"
        assert ws.cell(2, 1).value == 1
        assert ws.cell(3, 2).value == 4
        wb.close()

    def test_write_to_bytesio(self):
        buf = io.BytesIO()
        write_worksheet([{"A": "hello"}], buf)
        assert sheet_values(buf) == [("A",), ("hello",)]


class TestWriteWorksheets:
    def test_write_multiple_sheets(self, tmp_path):
        path = str(tmp_path / "multi_func.xlsx")
        write_worksheets(
            [("Sheet1", [{"A": 1}]), ("Sheet2", [{"B": 2}])],
            path,
        )

        wb = openpyxl.load_workbook(path)
        assert "Sheet1" in wb.sheetnames
        assert "Sheet2" in wb.sheetnames
        assert wb["Sheet1"].cell(2, 1).value == 1
        assert wb["Sheet2"].cell(2, 1).value == 2
        wb.close()


@pytest.mark.parametrize(
    "option, value",
    [
        ("password", "x"),
        ("protection", {}),
        ("properties", {"title": "t"}),
        ("defined_names", {"Total": "=Sheet1!$A$1"}),
        ("vba_project", "vbaProject.bin"),
    ],
)
def test_sheet_refuses_a_workbook_wide_option(option, value):
    """These belong to FastExcel(...), not to one sheet."""
    with pytest.raises(TypeError, match=rf"unexpected keyword argument '{option}'"):
        FastExcel(io.BytesIO()).sheet("S", [{"a": 1}], **{option: value})
