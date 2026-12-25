"""Chartsheets: a tab that is only a chart, drawn from a data sheet."""

import io
import re
import zipfile

import pandas as pd
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheets

ROWS = [{"region": "N", "q1": 1, "q2": 2}, {"region": "S", "q1": 3, "q2": 4}]
CHART = {"type": "column", "series": ["q1", "q2"], "categories": "region", "title": "Q"}


def _parts(buf):
    z = zipfile.ZipFile(buf)
    workbook = z.read("xl/workbook.xml").decode()
    return z, re.findall(r'<sheet name="([^"]+)"', workbook)


def test_fast_excel_places_the_tab_where_it_was_called():
    buf = io.BytesIO()
    (
        FastExcel(buf)
        .chartsheet("Overview", source="Sales", chart=CHART)
        .sheet("Sales", ROWS)
        .sheet("Other", ROWS)
        .chartsheet("End", source="Other", chart={"type": "line", "series": ["q2"]})
        .save()
    )
    z, tabs = _parts(buf)
    assert tabs == ["Overview", "Sales", "Other", "End"]
    assert len([n for n in z.namelist() if n.startswith("xl/chartsheets/sheet")]) == 2
    chart = z.read("xl/charts/chart1.xml").decode()
    assert "Sales!$B$2:$B$3" in chart and "Sales!$A$2:$A$3" in chart


def test_write_worksheets_defaults_to_after_the_data():
    buf = io.BytesIO()
    write_worksheets([("Sales", ROWS)], buf, chartsheets={"Chart": {"source": "Sales", **CHART}})
    assert _parts(buf)[1] == ["Sales", "Chart"]


def test_header_row_moves_the_ranges():
    buf = io.BytesIO()
    write_worksheets(
        [("Sales", ROWS)],
        buf,
        header_row={"Sales": 2},
        chartsheets={"C": {"source": "Sales", "type": "line", "series": ["q1"]}},
    )
    chart = zipfile.ZipFile(buf).read("xl/charts/chart1.xml").decode()
    assert "Sales!$B$4:$B$5" in chart


@pytest.mark.parametrize(
    "spec, match",
    [
        ({"type": "line", "series": ["q1"]}, "needs 'source'"),
        ({"source": "Nope", "type": "line", "series": ["q1"]}, "no data sheet named 'Nope'"),
        ({"source": "Sales", "type": "line", "series": ["zz"]}, "no column 'zz'"),
        ({"source": "Sales", "type": "line", "series": ["q1"], "row": 3}, "'row' places a chart"),
        (
            {"source": "Sales", "type": "line", "series": ["q1"], "width": 600},
            "'width' sizes a chart",
        ),
        (
            {"source": "Sales", "type": "line", "series": ["q1"], "height": 400},
            "'height' sizes a chart",
        ),
        (
            {"source": "Sales", "type": "line", "series": ["q1"], "colour": 1},
            "unknown key 'colour'",
        ),
        (
            {"source": "Sales", "type": "line", "series": ["q1"], "position": -1},
            "'position' is out of range: -1",
        ),
    ],
)
def test_bad_chartsheets_are_refused(spec, match):
    with pytest.raises(ValueError, match=match):
        write_worksheets([("Sales", ROWS)], io.BytesIO(), chartsheets={"C": spec})


def test_a_name_taken_by_a_data_sheet_is_refused():
    """A runtime error, like two data sheets with one name."""
    with pytest.raises(RuntimeError, match="already been used"):
        write_worksheets(
            [("Sales", ROWS)],
            io.BytesIO(),
            chartsheets={"Sales": {"source": "Sales", "type": "line", "series": ["q1"]}},
        )


def test_csv_warns_that_it_is_dropped():
    with pytest.warns(UserWarning, match="chartsheet"):
        FastExcel(io.BytesIO(), output_format="csv").sheet("S", ROWS).chartsheet(
            "C", source="S", chart=CHART
        ).save()


def test_a_chartsheet_name_cannot_be_added_twice():
    fe = FastExcel(io.BytesIO()).chartsheet("C", source="Sales", chart=CHART)
    with pytest.raises(RuntimeError, match="already added"):
        fe.chartsheet("C", source="Sales", chart=CHART)


def test_password_and_protection_lock_the_chartsheet_too():
    buf = io.BytesIO()
    (
        FastExcel(buf, password="pw", protection={"contents": True})
        .chartsheet("C", source="Sales", chart=CHART)
        .sheet("Sales", ROWS)
        .save()
    )
    z, names = _parts(buf)
    chart_xml = z.read("xl/chartsheets/sheet1.xml").decode()
    assert "<sheetProtection" in chart_xml and "password=" in chart_xml


@pytest.mark.parametrize(
    "kwargs, locked",
    [
        ({"password": "x"}, True),
        ({"protection": {}}, True),
        ({"protection": {"edit_objects": True}}, False),
    ],
)
def test_a_protected_chartsheet_locks_its_chart_unless_edit_objects(kwargs, locked):
    buf = io.BytesIO()
    FastExcel(buf, **kwargs).chartsheet("C", source="Sales", chart=CHART).sheet(
        "Sales", ROWS
    ).save()
    z, _ = _parts(buf)
    xml = z.read("xl/chartsheets/sheet1.xml").decode()
    assert 'content="1"' in xml
    assert ('objects="1"' in xml) is locked


@pytest.mark.parametrize("rows", [[], pd.DataFrame({"q1": []})], ids=["no-columns", "no-rows"])
def test_an_empty_source_says_it_has_no_data(rows):
    spec = {"source": "Sales", "type": "line", "series": ["q1"]}
    with pytest.raises(ValueError, match="sheet 'Sales' has no data rows to chart"):
        write_worksheets([("Sales", rows)], io.BytesIO(), chartsheets={"C": spec})


def test_chartsheet_dict_with_source_is_refused():
    with pytest.raises(ValueError, match="cannot hold source"):
        FastExcel(io.BytesIO()).chartsheet(
            "C", source="S", chart={"type": "line", "series": ["a"], "source": "X"}
        )
