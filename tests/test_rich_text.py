"""``RichText``: one cell, more than one style."""

import io
import re
import zipfile

import pandas as pd
import pytest

from rustpy_xlsxwriter import Format, RichText, write_csv, write_worksheet

BOLD = Format().set_bold()


def _xml(**kwargs):
    buf = io.BytesIO()
    write_worksheet(**kwargs, file_name=buf)
    z = zipfile.ZipFile(buf)
    return z.read("xl/worksheets/sheet1.xml").decode() + "".join(
        z.read(n).decode() for n in z.namelist() if n.endswith("sharedStrings.xml")
    )


def _runs(xml):
    """(bold, text) per run of the first rich string."""
    return [
        ("<b/>" in props, text)
        for props, text in re.findall(r"<r>(?:<rPr>(.*?)</rPr>)?<t[^>]*>([^<]*)</t></r>", xml)
    ]


@pytest.mark.parametrize("dedupe", [False, True], ids=["inline", "shared"])
def test_records_write_the_styled_runs(dedupe):
    rich = RichText(("Total: ", BOLD), "5 items")
    xml = _xml(records=[{"a": rich}], dedupe_strings=dedupe)
    assert _runs(xml) == [(True, "Total: "), (False, "5 items")]


def test_an_object_column_carries_it():
    df = pd.DataFrame({"a": [RichText("x", ("y", BOLD)), "plain"]})
    xml = _xml(records=df)
    assert _runs(xml) == [(False, "x"), (True, "y")]
    assert "plain" in xml


def test_cells_take_it():
    xml = _xml(records=[{"a": 1}], header_row=1, cells={"A1": RichText(("Big", BOLD), " title")})
    assert _runs(xml) == [(True, "Big"), (False, " title")]


def test_csv_and_str_give_the_plain_text():
    rich = RichText(("Total: ", BOLD), "5")
    assert str(rich) == "Total: 5"
    buf = io.BytesIO()
    write_csv([{"a": rich}], buf)
    assert buf.getvalue() == b"a\nTotal: 5\n"


@pytest.mark.parametrize(
    "segments, match",
    [
        ((), "at least one segment"),
        (("",), "cannot be empty"),
        ((("x", "not a format"),), "text, or \\(text, Format\\) pairs"),
        ((1,), "text, or \\(text, Format\\) pairs"),
    ],
)
def test_bad_segments_are_refused(segments, match):
    with pytest.raises(ValueError, match=match):
        RichText(*segments)


def test_an_over_long_rich_text_names_its_location():
    with pytest.raises(ValueError, match="record 0, key 'r': a string of 40000 characters"):
        write_worksheet([{"r": RichText("x" * 40000)}], io.BytesIO())
