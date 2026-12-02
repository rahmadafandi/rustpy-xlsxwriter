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
        [{"text": "Note", "fill": "#FFF2CC", "border": "#BF9000", "font_color": "red",
          "font_size": 14, "bold": True, "italic": True, "align": "center", "valign": "middle"}]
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


def test_two_at_one_cell_are_refused():
    with pytest.raises(ValueError, match=r"textboxes\[0\] and textboxes\[1\] are both at row 0, col 0"):
        write_worksheet(ROWS, io.BytesIO(), textboxes=[{"text": "one"}, {"text": "two"}])
