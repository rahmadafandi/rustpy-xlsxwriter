"""Bugs this library shipped that came from rust_xlsxwriter and were fixed by
moving from 0.102 to 0.105. Each test failed on 0.102, except the inline
string case, which was always right and is here as the control, so a
downgrade, or a regression upstream, shows up here first.
"""

import io
import re
import zipfile

import openpyxl
import pytest

from rustpy_xlsxwriter import Format, write_worksheet

ROWS = [{"a": "x"}, {"a": "total"}]


def _xml(buf, part="xl/worksheets/sheet1.xml"):
    buf.seek(0)
    return zipfile.ZipFile(buf).read(part).decode()


@pytest.mark.parametrize(
    "option",
    [{"row_formats": {2: Format().set_bold()}}, {"row_heights": {2: 30}}],
    ids=["row_formats", "row_heights"],
)
def test_options_on_the_last_row_write_it_once(option):
    """In constant-memory mode the last row was written twice when it had row
    options, and Excel reports two rows with one number as a corrupt file."""
    buf = io.BytesIO()
    write_worksheet(ROWS, buf, **option)
    assert len(re.findall(r'<row r="3"[ >/]', _xml(buf))) == 1


@pytest.mark.parametrize("dedupe", [False, True], ids=["inline", "shared"])
def test_text_that_looks_like_rich_string_xml_is_kept_as_text(dedupe):
    """The shared-string table wrote ``<r>...</r>`` unescaped: the first came
    back empty, the second as ``x``."""
    values = ["<r>abc</r>", "<r><t>x</t></r>"]
    buf = io.BytesIO()
    write_worksheet([{"a": v} for v in values], buf, dedupe_strings=dedupe)
    buf.seek(0)
    sheet = openpyxl.load_workbook(buf).active
    assert [r[0].value for r in sheet.iter_rows(min_row=2)] == values


def test_two_digit_text_year_uses_the_schema_attribute_name():
    buf = io.BytesIO()
    write_worksheet([{"y": "99"}], buf, ignore_errors={"y": "two_digit_text_year"})
    xml = _xml(buf)
    assert 'twoDigitTextYear="1"' in xml
    assert "TwoDigitTextYear" not in xml


@pytest.mark.parametrize("icons", ["3_stars", "3_triangles", "5_boxes"])
def test_reverse_and_icons_only_reach_the_newer_icon_sets(icons):
    """Excel 2010 icon sets dropped ``reverse`` and ``icons_only``."""
    buf = io.BytesIO()
    write_worksheet(
        [{"s": 1}, {"s": 2}],
        buf,
        conditional_formats={
            "s": {"type": "icon_set", "icons": icons, "reverse": True, "icons_only": True}
        },
    )
    tag = re.search(r"<x14:iconSet [^>]*>", _xml(buf)).group(0)
    assert 'showValue="0"' in tag
    assert 'reverse="1"' in tag
