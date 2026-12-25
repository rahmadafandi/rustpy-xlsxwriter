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
    xml = _chart_xml(
        {"type": "pie", "series": [{"values": "sales", "point_colors": ["red", "#00FF00"]}]}
    )
    assert xml.count("<c:dPt>") == 2
    assert 'val="FF0000"' in xml and 'val="00FF00"' in xml


@pytest.mark.parametrize(
    "spec, tag",
    [
        ("linear", '<c:trendlineType val="linear"/>'),
        ({"type": "polynomial", "order": 3}, '<c:order val="3"/>'),
        ({"type": "moving_average", "period": 3}, '<c:period val="3"/>'),
        ({"type": "polynomial", "order": 6}, '<c:order val="6"/>'),
        ({"type": "moving_average", "period": 4}, '<c:period val="4"/>'),
    ],
)
def test_trendline(spec, tag):
    xml = _chart_xml(
        {
            "type": "scatter",
            "categories": "share",
            "series": [{"values": "sales", "trendline": spec}],
        }
    )
    assert tag in xml


def test_trendline_equation_and_r_squared():
    xml = _chart_xml(
        {
            "type": "line",
            "series": [
                {
                    "values": "sales",
                    "trendline": {
                        "type": "linear",
                        "equation": True,
                        "r_squared": True,
                        "name": "fit",
                    },
                }
            ],
        }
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
        {
            "type": "line",
            "y2_axis": "Share",
            "series": ["sales", {"values": "share", "secondary_axis": True}],
        }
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
        ({"values": "sales", "trendline": {"type": "moving_average", "period": 256}}, "period"),
    ],
)
def test_bad_series_options_are_refused(series, match):
    with pytest.raises(ValueError, match=match):
        _chart_xml({"type": "column", "series": [series]})


def test_color_on_a_scatter_goes_on_the_markers_and_keeps_the_line_hidden():
    xml = _chart_xml(
        {
            "type": "scatter",
            "categories": "sales",
            "series": [{"values": "share", "color": "#FF0000"}],
        }
    )
    assert re.search(
        r'<c:marker><c:symbol val="diamond"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"', xml
    )
    assert re.search(r'<a:ln w="28575"><a:noFill/>', xml)


def test_color_on_a_marked_radar_colours_line_and_markers():
    xml = _chart_xml(
        {"type": "radar_with_markers", "series": [{"values": "sales", "color": "#00FF00"}]}
    )
    assert re.search(
        r'<c:marker><c:symbol val="diamond"/><c:spPr><a:solidFill><a:srgbClr val="00FF00"', xml
    )
    assert re.search(r'<a:ln[^>]*><a:solidFill><a:srgbClr val="00FF00"', xml)


def test_error_bars_on_a_bar_chart_run_along_x():
    xml = _chart_xml({"type": "bar", "series": [{"values": "sales", "error_bars": "std_err"}]})
    assert '<c:errBars><c:errBarType val="both"/><c:errValType val="stdErr"/>' in xml


@pytest.mark.parametrize("kind", ["pie", "doughnut", "radar", "radar_with_markers", "radar_filled"])
@pytest.mark.parametrize("extra", [{"trendline": "linear"}, {"error_bars": "std_err"}])
def test_pie_doughnut_and_radar_take_no_trendline_or_error_bars(kind, extra):
    with pytest.raises(ValueError, match="takes no trendline or error_bars"):
        _chart_xml({"type": kind, "series": [{"values": "sales", **extra}]})


@pytest.mark.parametrize(
    "trendline, match",
    [
        ({"type": "polynomial", "order": 7}, "'order' must be 2 to 6, not 7"),
        ({"type": "moving_average", "period": 256}, "'period' must be 2 to 255, not 256"),
        ({"type": "moving_average", "period": 1}, "'period' must be 2 to 255, not 1"),
    ],
)
def test_trendline_limits_are_said_up_front(trendline, match):
    with pytest.raises(ValueError, match=match):
        _chart_xml({"type": "line", "series": [{"values": "sales", "trendline": trendline}]})


@pytest.mark.parametrize(
    "spec",
    [
        {"type": "fixed", "value": 0},
        {"type": "fixed", "value": -1},
        {"type": "percent", "value": -1},
        {"type": "std_dev", "value": -0.5},
        {"type": "percent", "value": float("nan")},
        {"type": "fixed", "value": float("inf")},
    ],
)
def test_error_bars_outside_excels_limits_are_refused(spec):
    with pytest.raises(ValueError, match="error_bars 'value' must be a finite number"):
        _chart_xml({"type": "column", "series": [{"values": "sales", "error_bars": spec}]})


def test_zero_percent_error_bars_are_allowed():
    spec = {"type": "percent", "value": 0}
    assert '<c:val val="0"/>' in _chart_xml(
        {"type": "column", "series": [{"values": "sales", "error_bars": spec}]}
    )


@pytest.mark.parametrize(
    "trendline, match",
    [
        ({"type": "polynomial", "order": 300}, "'order' must be 2 to 6, not 300"),
        ({"type": "moving_average", "period": -1}, "'period' must be 2 to 255, not -1"),
        ({"type": "polynomial", "order": 10**30}, "'order' is out of range"),
    ],
)
def test_an_out_of_range_trendline_int_is_a_value_error(trendline, match):
    with pytest.raises(ValueError, match=match):
        _chart_xml({"type": "line", "series": [{"values": "sales", "trendline": trendline}]})


@pytest.mark.parametrize(
    "series, match",
    [
        ({"trendline": {"type": "linear", "order": 4}}, "'order' only applies to 'polynomial'"),
        (
            {"trendline": {"type": "polynomial", "period": 2}},
            "'period' only applies to 'moving_average'",
        ),
        ({"error_bars": {"type": "std_err", "value": 3}}, "'std_err' error bars take no 'value'"),
    ],
)
def test_a_key_the_kind_ignores_is_refused(series, match):
    with pytest.raises(ValueError, match=match):
        _chart_xml({"type": "line", "series": [{"values": "sales", **series}]})
