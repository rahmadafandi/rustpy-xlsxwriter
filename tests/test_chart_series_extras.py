"""Chart series styling: colour, point colours, trendline, error bars and the
secondary axis."""

import io
import re
import zipfile

import pytest

from rustpy_xlsxwriter import write_worksheet

ROWS = [{"m": f"m{i}", "sales": i * 10, "share": i / 10} for i in range(1, 6)]


def _chart_xml(chart):
    buf = io.BytesIO()
    write_worksheet(ROWS, buf, charts=[chart])
    return zipfile.ZipFile(buf).read("xl/charts/chart1.xml").decode()


def test_color_fills_a_column_and_lines_a_line():
    column = _chart_xml({"type": "column", "series": [{"values": "sales", "color": "#1F4E78"}]})
    assert re.search(r"<c:spPr><a:solidFill><a:srgbClr val=\"1F4E78\"", column)
    line = _chart_xml({"type": "line", "series": [{"values": "sales", "color": "#1F4E78"}]})
    assert re.search(r"<a:ln[^>]*><a:solidFill><a:srgbClr val=\"1F4E78\"", line)


def test_point_colors_give_each_point_its_own():
    xml = _chart_xml({"type": "pie", "series": [{"values": "sales", "point_colors": ["red", "#00FF00"]}]})
    assert xml.count("<c:dPt>") == 2
    assert 'val="FF0000"' in xml and 'val="00FF00"' in xml


@pytest.mark.parametrize(
    "spec, tag",
    [
        ("linear", '<c:trendlineType val="linear"/>'),
        ({"type": "polynomial", "order": 3}, '<c:order val="3"/>'),
        ({"type": "moving_average", "period": 3}, '<c:period val="3"/>'),
    ],
)
def test_trendline(spec, tag):
    xml = _chart_xml({"type": "scatter", "categories": "share", "series": [{"values": "sales", "trendline": spec}]})
    assert tag in xml


def test_trendline_equation_and_r_squared():
    xml = _chart_xml(
        {"type": "line", "series": [{"values": "sales", "trendline": {"type": "linear", "equation": True, "r_squared": True, "name": "fit"}}]}
    )
    assert '<c:dispEq val="1"/>' in xml and '<c:dispRSqr val="1"/>' in xml
    assert "<c:name>fit</c:name>" in xml


@pytest.mark.parametrize(
    "spec, tag",
    [
        ("std_err", '<c:errValType val="stdErr"/>'),
        ({"type": "percent", "value": 7}, '<c:val val="7"/>'),
        ({"type": "fixed", "value": 2.5}, '<c:val val="2.5"/>'),
    ],
)
def test_error_bars(spec, tag):
    xml = _chart_xml({"type": "column", "series": [{"values": "sales", "error_bars": spec}]})
    assert "<c:errBars>" in xml and tag in xml


def test_secondary_axis_and_its_title():
    xml = _chart_xml(
        {"type": "line", "y2_axis": "Share", "series": ["sales", {"values": "share", "secondary_axis": True}]}
    )
    assert xml.count("<c:lineChart>") == 2
    assert "Share" in xml


@pytest.mark.parametrize(
    "series, match",
    [
        ({"values": "sales", "colour": "red"}, "unknown key 'colour'"),
        ({"values": "sales", "trendline": "cubic"}, "unknown trendline 'cubic'"),
        ({"values": "sales", "trendline": {"order": 2}}, "needs 'type'"),
        ({"values": "sales", "error_bars": "fixed"}, "need a 'value'"),
        ({"values": "sales", "error_bars": {"type": "range"}}, "unknown error_bars 'range'"),
        ({"values": "sales", "color": "notacolor"}, "notacolor"),
        ({"values": "sales", "trendline": {"type": "moving_average", "period": 9}}, "period"),
    ],
)
def test_bad_series_options_are_refused(series, match):
    with pytest.raises(ValueError, match=match):
        _chart_xml({"type": "column", "series": [series]})
