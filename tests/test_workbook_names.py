"""Names a workbook shares across sheets, checked before anything is written."""

import io

import pytest

from rustpy_xlsxwriter import FastExcel, write_csv, write_worksheet, write_worksheets

ROWS = [{"a": 1, "b": 2}]


def test_a_table_name_used_on_two_sheets_is_refused_up_front():
    with pytest.raises(ValueError, match=r"^table: the name 'sales' is used on sheets 'A' and 'B'"):
        write_worksheets(
            [("A", ROWS), ("B", ROWS)],
            io.BytesIO(),
            table={"A": {"name": "Sales"}, "B": {"name": "sales"}},
        )


def test_a_table_name_that_is_also_a_defined_name_is_refused():
    with pytest.raises(ValueError, match=r"^table: the name 'Rates' on sheet 'Sheet1'"):
        write_worksheet(
            ROWS, io.BytesIO(), table={"name": "Rates"}, defined_names={"rates": "=Sheet1!$A$1"}
        )


def test_distinct_table_names_still_write():
    write_worksheets(
        [("A", ROWS), ("B", ROWS)],
        io.BytesIO(),
        table={"A": {"name": "First"}, "B": {"name": "Second"}},
    )


def test_a_chartsheet_error_names_the_chartsheet():
    excel = FastExcel(io.BytesIO()).sheet("S", ROWS)
    excel.chartsheet("C", "Nope", {"type": "line", "series": ["a"]})
    with pytest.raises(ValueError, match=r"^chartsheet 'C': no data sheet named 'Nope'"):
        excel.save()


def test_datetime64_ns_in_records_keeps_its_nanoseconds_in_csv():
    np = pytest.importorskip("numpy")
    pytest.importorskip("pandas")
    buf = io.BytesIO()
    write_csv([{"t": np.datetime64("2026-01-01T00:00:00.123456789", "ns")}], buf)
    assert buf.getvalue().decode().splitlines()[1] == "2026-01-01T00:00:00.123456789"


def test_url_columns_given_a_str_is_refused_by_name():
    with pytest.raises(TypeError, match=r"^url_columns: a list of column names, not a str"):
        write_worksheet([{"a": "https://example.com"}], io.BytesIO(), url_columns="a")
