"""``textboxes``: text floating above the grid, placed by row and column."""

import io
import re
import zipfile

import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet

ROWS = [{"a": 1}, {"a": 2}]


def _drawing(textboxes, **kwargs):
    buf = io.BytesIO()
    write_worksheet(ROWS, buf, textboxes=textboxes, **kwargs)
    return zipfile.ZipFile(buf).read("xl/drawings/drawing1.xml").decode()


@pytest.mark.parametrize("dedupe", [False, True], ids=["constant-memory", "buffered"])
def test_text_and_anchor(dedupe):
    xml = _drawing([{"text": "Provisional", "row": 1, "col": 6}], dedupe_strings=dedupe)
    assert "Provisional" in xml
    assert "<xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>" in xml


def test_styling():
    xml = _drawing(
        [
            {
                "text": "Note",
                "fill": "#FFF2CC",
                "border": "#BF9000",
                "font_color": "red",
                "font_size": 14,
                "bold": True,
                "italic": True,
                "align": "center",
                "valign": "middle",
            }
        ]
    )
    assert 'val="FFF2CC"' in xml and 'val="BF9000"' in xml and 'val="FF0000"' in xml
    assert 'sz="1400"' in xml and 'b="1"' in xml and 'i="1"' in xml
    assert 'anchor="ctr"' in xml and 'algn="ctr"' in xml


def test_no_border():
    assert re.search(r"<a:ln [^>]*><a:noFill/></a:ln>", _drawing([{"text": "x", "border": False}]))


def test_several_and_fast_excel():
    buf = io.BytesIO()
    FastExcel(buf).sheet("S", ROWS, textboxes=[{"text": "one"}, {"text": "two", "row": 5}]).save()
    xml = zipfile.ZipFile(buf).read("xl/drawings/drawing1.xml").decode()
    assert "one" in xml and "two" in xml


@pytest.mark.parametrize(
    "box, match",
    [
        ({}, "needs 'text'"),
        ({"text": "x", "colour": "red"}, "unknown key 'colour'"),
        ({"text": "x", "align": "middle"}, "unknown align"),
        ({"text": "x", "valign": "center"}, "unknown valign"),
        ({"text": "x", "border": 3}, "colour, or False"),
    ],
)
def test_bad_input_is_refused(box, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet(ROWS, io.BytesIO(), textboxes=[box])


@pytest.mark.parametrize("size", [0, -1, 0.4, 4001, 10_000, float("nan")])
def test_a_font_size_outside_excels_range_is_refused(size):
    with pytest.raises(ValueError, match="'font_size' must be 1 to 4000 points"):
        _drawing([{"text": "x", "font_size": size}])


@pytest.mark.parametrize(
    "box, match",
    [
        (
            {"height": 4_000_000_000},
            "'height' makes it 4000000000 px, which reaches past Excel's last row",
        ),
        (
            {"width": 2_000_000},
            "'width' makes it 2000000 px, which reaches past Excel's last column",
        ),
        ({"row": 1_048_576}, "'row' must be 0 to 1048575"),
        ({"row": 1_048_575}, "its default height makes it 120 px"),
        ({"col": 16_383}, "its default width makes it 192 px"),
    ],
)
def test_a_textbox_past_excels_limits_is_refused(box, match):
    with pytest.raises(ValueError, match=match):
        _drawing([{"text": "x", **box}])


@pytest.mark.parametrize("key", ["width", "height"])
@pytest.mark.parametrize("size", [0, 4])
def test_a_size_the_crate_would_ignore_is_refused(key, size):
    """Below 5 px the crate keeps its 192 x 120 default, which also slipped
    past the edge check at the last column or row."""
    with pytest.raises(
        ValueError, match=rf"textboxes\[0\]: '{key}' must be at least 5, not {size}"
    ):
        _drawing([{"text": "x", key: size, "row": 1_048_574, "col": 16_381}])


def test_the_smallest_size_is_kept():
    assert '<a:ext cx="47625" cy="47625"/>' in _drawing([{"text": "x", "width": 5, "height": 5}])


def test_two_at_one_cell_are_refused():
    with pytest.raises(
        ValueError, match=r"textboxes\[0\] and textboxes\[1\] are both at row 0, col 0"
    ):
        write_worksheet(ROWS, io.BytesIO(), textboxes=[{"text": "one"}, {"text": "two"}])
