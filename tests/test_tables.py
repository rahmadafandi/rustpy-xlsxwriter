"""Excel tables over the written data.

A table is the header row and the data below it, registered as one object:
filter buttons, a style, structured references, and a totals row that ignores
filtered-out rows. ``table=True`` uses Excel's defaults; a dict picks the name,
the style and the stripes.
"""

import io
import warnings
import zipfile

import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

ROWS = [
    {"region": "North", "amount": 10.0, "units": 2},
    {"region": "South", "amount": 20.0, "units": 3},
    {"region": "East", "amount": 30.0, "units": 5},
]


def _book(rows=ROWS, **kwargs):
    buf = io.BytesIO()
    write_worksheet(rows, buf, sheet_name="Data", **kwargs)
    buf.seek(0)
    return openpyxl.load_workbook(buf), buf


def _only_table(book, sheet="Data"):
    tables = book[sheet].tables
    assert len(tables) == 1
    return next(iter(tables.values()))


def _sheet_xml(buf):
    buf.seek(0)
    return zipfile.ZipFile(buf).read("xl/worksheets/sheet1.xml").decode()


def test_table_true_covers_the_header_and_data():
    book, buf = _book(table=True)
    table = _only_table(book)
    assert table.ref == "A1:C4"
    assert [c.name for c in table.tableColumns] == ["region", "amount", "units"]
    assert table.tableStyleInfo.name == "TableStyleMedium9"
    assert table.tableStyleInfo.showRowStripes
    assert table.autoFilter is not None
    # The table carries its own filter; a sheet-level one would overlap it.
    assert "<autoFilter" not in _sheet_xml(buf)
    sheet = book["Data"]
    assert [c.value for c in sheet[1]] == ["region", "amount", "units"]
    assert sheet["B4"].value == 30.0


@pytest.mark.parametrize("style", ["light1", "Light 1", "Table Style Light 1", "TableStyleLight1"])
def test_style_names_are_forgiving(style):
    book, _ = _book(table={"style": style})
    assert _only_table(book).tableStyleInfo.name == "TableStyleLight1"


def test_table_options():
    book, _ = _book(
        table={
            "name": "Sales",
            "style": "none",
            "banded_rows": False,
            "banded_columns": True,
            "first_column": True,
            "last_column": True,
            "autofilter": False,
        }
    )
    table = _only_table(book)
    assert table.name == "Sales"
    info = table.tableStyleInfo
    assert info.name == "TableStyleNone" or info.name is None
    assert not info.showRowStripes
    assert info.showColumnStripes
    assert info.showFirstColumn
    assert info.showLastColumn
    assert table.autoFilter is None


def test_totals_become_the_table_total_row():
    book, _ = _book(
        table=True, totals_row={"amount": "sum", "units": "average"}, totals_label="Total"
    )
    table = _only_table(book)
    assert table.ref == "A1:C5"
    assert table.totalsRowCount == 1
    by_name = {c.name: c for c in table.tableColumns}
    assert by_name["amount"].totalsRowFunction == "sum"
    assert by_name["units"].totalsRowFunction == "average"
    assert by_name["region"].totalsRowLabel == "Total"
    sheet = book["Data"]
    assert sheet["A5"].value == "Total"
    assert sheet["B5"].value == "=SUBTOTAL(109,[amount])"
    assert sheet["C5"].value == "=SUBTOTAL(101,[units])"


def test_product_and_raw_formulas_are_custom_totals():
    book, _ = _book(
        table=True, totals_row={"amount": "product", "units": "=MAX({col}{first}:{col}{last})"}
    )
    by_name = {c.name: c for c in _only_table(book).tableColumns}
    assert by_name["amount"].totalsRowFunction == "custom"
    assert by_name["units"].totalsRowFunction == "custom"
    sheet = book["Data"]
    assert sheet["B5"].value == "=SUBTOTAL(106,[amount])"
    assert sheet["C5"].value == "=MAX(C2:C4)"


def test_header_and_totals_formats_survive():
    from rustpy_xlsxwriter import Format

    book, _ = _book(
        table=True,
        bold_headers=True,
        totals_row={"amount": "sum"},
        totals_format=Format().set_italic(),
    )
    sheet = book["Data"]
    assert all(c.font.b for c in sheet[1])
    assert sheet["B5"].font.i


def test_a_sheet_autofilter_alongside_a_table_is_refused():
    with pytest.raises(ValueError, match="table.*autofilter"):
        _book(table=True, autofilter=True)


@pytest.mark.parametrize(
    ("table", "match"),
    [
        ({"styel": "light1"}, "table: unknown key 'styel'"),
        ({"style": "medium99"}, "table: unknown style 'medium99'"),
        ({"name": "has space"}, "table: "),
        ("yes", "table must be True or a dict"),
    ],
)
def test_bad_options_are_refused(table, match):
    with pytest.raises(ValueError, match=match):
        _book(table=table)


def test_an_empty_header_is_refused():
    with pytest.raises(ValueError, match="table.*empty"):
        _book(rows=[{"": 1, "b": 2}], table=True)


def test_no_rows_still_makes_a_valid_table():
    pd = pytest.importorskip("pandas")
    book, _ = _book(rows=pd.DataFrame({"a": pd.Series([], dtype=float)}), table=True)
    assert _only_table(book).ref == "A1:A2"


def test_header_row_offset_and_formula_columns():
    book, _ = _book(
        table=True,
        header_row=2,
        merge_ranges=[(0, 0, 0, 3, "Report")],
        formula_columns={"value": "=B{row}*C{row}"},
    )
    table = _only_table(book)
    assert table.ref == "A3:D6"
    assert [c.name for c in table.tableColumns][-1] == "value"


@pytest.mark.parametrize("kind", ["pandas", "polars", "generator"])
def test_every_input_kind(kind):
    if kind == "generator":
        data = (row for row in ROWS)
    else:
        lib = pytest.importorskip(kind)
        data = lib.DataFrame(ROWS)
    book, _ = _book(rows=data, table=True)
    assert _only_table(book).ref == "A1:C4"


def test_nothing_is_printed(capfd):
    """Constant-memory mode prints a line for every write to a flushed row."""
    _book(table=True, totals_row={"amount": "sum"})
    assert capfd.readouterr().err == ""


def test_write_worksheets_per_sheet():
    buf = io.BytesIO()
    write_worksheets(
        [("A", ROWS), ("B", ROWS), ("C", ROWS)],
        buf,
        table={"A": True, "B": {"name": "Bee"}},
    )
    book = openpyxl.load_workbook(buf)
    a, b = _only_table(book, "A"), _only_table(book, "B")
    assert b.name == "Bee"
    assert a.name != b.name
    assert not book["C"].tables


def test_a_table_name_used_twice_is_refused():
    with pytest.raises(ValueError, match="Same"):
        write_worksheets(
            [("A", ROWS), ("B", ROWS)], io.BytesIO(), table={"general": {"name": "Same"}}
        )


@pytest.mark.parametrize("table", [True, {}])
def test_fast_excel(table):
    buf = io.BytesIO()
    FastExcel(buf).sheet("S", ROWS, table=table).save()
    book = openpyxl.load_workbook(buf)
    assert _only_table(book, "S").ref == "A1:C4"


def test_csv_output_warns_that_it_is_dropped():
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        FastExcel(io.BytesIO(), output_format="csv").sheet("S", ROWS, table=True).save()
    assert any("table" in str(w.message) for w in caught)


def test_a_table_over_empty_records_is_skipped():
    buf = io.BytesIO()
    write_worksheet([], buf, table=True)
    buf.seek(0)
    assert not openpyxl.load_workbook(buf).active.tables
