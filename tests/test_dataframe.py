import io

import openpyxl
import pandas as pd
import pytest

from rustpy_xlsxwriter import FastExcel, write_csv, write_worksheet

from conftest import XLSX_MAGIC


class TestDataFrameSingleSheet:
    def test_content_roundtrip(self, tmp_path):
        df = pd.DataFrame(
            {"Name": ["Alice", "Bob"], "Age": [30, 25], "Score": [95.5, 88.0]}
        )
        path = str(tmp_path / "df.xlsx")
        FastExcel(path).sheet("Sheet1", df).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert [ws.cell(1, c).value for c in range(1, 4)] == ["Name", "Age", "Score"]
        assert ws.cell(2, 1).value == "Alice"
        assert ws.cell(2, 2).value == pytest.approx(30.0)
        assert ws.cell(2, 3).value == pytest.approx(95.5)
        assert ws.cell(3, 1).value == "Bob"
        wb.close()

    def test_empty_dataframe(self, tmp_path):
        df = pd.DataFrame({"A": [], "B": []})
        path = str(tmp_path / "df_empty.xlsx")
        FastExcel(path).sheet("Sheet1", df).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(1, 1).value == "A"
        assert ws.cell(1, 2).value == "B"
        assert ws.cell(2, 1).value is None
        wb.close()

    def test_mixed_column_types(self, tmp_path):
        df = pd.DataFrame(
            {
                "int_col": [1, 2],
                "float_col": [1.5, 2.5],
                "str_col": ["a", "b"],
            }
        )
        path = str(tmp_path / "df_mixed.xlsx")
        FastExcel(path).sheet("Sheet1", df).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(2, 1).value == 1
        assert ws.cell(2, 2).value == pytest.approx(1.5)
        assert ws.cell(2, 3).value == "a"
        wb.close()

    def test_with_bytesio(self):
        buf = io.BytesIO()
        df = pd.DataFrame({"X": [10, 20]})
        FastExcel(buf).sheet("Sheet1", df).save()
        buf.seek(0)
        assert buf.read(4) == XLSX_MAGIC


class TestDataFrameMultiSheet:
    def test_content_roundtrip(self, tmp_path):
        df1 = pd.DataFrame({"A": [1.0, 2.0]})
        df2 = pd.DataFrame({"B": [3.0, 4.0]})
        path = str(tmp_path / "df_multi.xlsx")
        FastExcel(path).sheet("Sheet1", df1).sheet("Sheet2", df2).save()

        wb = openpyxl.load_workbook(path)
        assert wb.sheetnames == ["Sheet1", "Sheet2"]
        assert wb["Sheet1"].cell(2, 1).value == pytest.approx(1.0)
        assert wb["Sheet2"].cell(2, 1).value == pytest.approx(3.0)
        wb.close()


class TestDataFrameNumpyTypes:
    def test_numpy_int_written_as_number(self, tmp_path):
        """numpy.int64 should be written as Excel number, not string."""
        df = pd.DataFrame({"A": [1, 2, 3]})
        path = str(tmp_path / "np_int.xlsx")
        FastExcel(path).sheet("Sheet1", df).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        val = ws.cell(2, 1).value
        assert isinstance(
            val, (int, float)
        ), f"Expected number, got {type(val).__name__}: {val!r}"
        assert val == pytest.approx(1.0)
        wb.close()

    def test_numpy_bool_written_as_boolean(self, tmp_path):
        """numpy.bool_ should be written as Excel boolean."""
        df = pd.DataFrame({"flag": [True, False]})
        path = str(tmp_path / "np_bool.xlsx")
        FastExcel(path).sheet("Sheet1", df).save()

        wb = openpyxl.load_workbook(path)
        ws = wb.active
        assert ws.cell(2, 1).value is True
        assert ws.cell(3, 1).value is False
        wb.close()


def _grouped(mixed):
    df = pd.DataFrame({"k": ["a", "a", "b"], "v": [1, 2, 3]}).groupby("k").sum()
    if mixed:
        # A mixed object column fails the Arrow export.
        df["m"] = ["x", 1]
    return df


@pytest.mark.parametrize("mixed", [False, True], ids=["arrow", "fallback"])
def test_a_named_index_is_not_written(mixed):
    """The Arrow path used to add a groupby's index as a last column."""
    buf = io.BytesIO()
    write_worksheet(_grouped(mixed), buf)
    buf.seek(0)
    header = [c.value for c in openpyxl.load_workbook(buf).active[1]]
    assert header == (["v", "m"] if mixed else ["v"])


def test_a_named_index_is_not_written_to_csv():
    buf = io.BytesIO()
    write_csv(_grouped(False), buf)
    assert buf.getvalue().decode().splitlines() == ["v", "3", "3"]


def test_a_named_index_cannot_be_selected():
    with pytest.raises(ValueError, match="'k' is not in the data"):
        write_worksheet(_grouped(False), io.BytesIO(), columns=["k"])


@pytest.mark.filterwarnings("ignore:The DataFrame has non-str index name")
def test_a_column_named_like_the_index_is_kept():
    """Index fields were dropped by name, taking the data column '0' too."""
    df = pd.DataFrame({"0": [1, 2], "x": [3, 4]}, index=pd.Index([1, 2], name=0))
    buf = io.BytesIO()
    write_worksheet(df, buf)
    buf.seek(0)
    ws = openpyxl.load_workbook(buf).active
    assert [[c.value for c in r] for r in ws.iter_rows()] == [["0", "x"], [1, 3], [2, 4]]
    buf = io.BytesIO()
    write_csv(df, buf)
    assert buf.getvalue().decode().splitlines() == ["0,x", "1,3", "2,4"]


def test_an_arrow_table_keeps_its_pandas_index_columns():
    """Only a pandas frame leaves its index out; a pyarrow Table lists it."""
    pa = pytest.importorskip("pyarrow")
    table = pa.Table.from_pandas(_grouped(False))
    buf = io.BytesIO()
    write_worksheet(table, buf, columns=["k", "v"])
    buf.seek(0)
    rows = [[c.value for c in r] for r in openpyxl.load_workbook(buf).active.iter_rows()]
    assert rows == [["k", "v"], ["a", 3], ["b", 3]]
    buf = io.BytesIO()
    write_csv(table, buf)
    assert buf.getvalue().decode().splitlines() == ["v,k", "3,a", "3,b"]


def test_a_dataframe_subclass_still_leaves_its_index_out():
    class Sub(pd.DataFrame):
        pass

    buf = io.BytesIO()
    write_csv(Sub(_grouped(False)), buf)
    assert buf.getvalue().decode().splitlines() == ["v", "3", "3"]
