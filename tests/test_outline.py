"""Collapsible row and column groups.

Row groups are given by sheet row index, matching ``row_heights``; column
groups by header name, matching everything else keyed by column. They are
applied at different points — rows before the data, columns once the headers
are known — so both are checked separately.

The XML is read directly: openpyxl exposes ``outlineLevel`` only through the
dimension objects it happens to have materialised, which made an earlier draft
of these tests report a group that was in fact written correctly.
"""

import re
import zipfile

import pytest
from conftest import sheet_xml

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

ROWS = [{"region": r, "q1": 1, "q2": 2, "total": 3} for r in "abcde"]


def _write(tmp_path, spec, rows=None, **kwargs):
    path = tmp_path / "o.xlsx"
    write_worksheet(rows if rows is not None else ROWS, str(path), outline=spec, **kwargs)
    return path


def _rows(path):
    """``(row number, outlineLevel or None, hidden)`` for each row element."""
    out = []
    for tag in re.findall(r"<row [^>]*>", sheet_xml(path)):
        level = re.search(r'outlineLevel="(\d+)"', tag)
        out.append(
            (
                int(re.search(r'r="(\d+)"', tag).group(1)),
                int(level.group(1)) if level else None,
                'hidden="1"' in tag,
            )
        )
    return out


def _cols(path):
    return re.findall(r'<col min="(\d+)" max="(\d+)"[^>]*outlineLevel="(\d+)"', sheet_xml(path))


# --- rows -------------------------------------------------------------------


def test_row_group_sets_the_outline_level(tmp_path):
    """The bracket, not just the hiding — this is what constant memory drops."""
    levels = {r: lvl for r, lvl, _ in _rows(_write(tmp_path, {"rows": [{"from": 2, "to": 4}]}))}
    assert [levels.get(r) for r in (3, 4, 5)] == [1, 1, 1]
    assert levels.get(2) is None


def test_collapsed_row_group_hides_and_brackets(tmp_path):
    rows = _rows(_write(tmp_path, {"rows": [{"from": 2, "to": 4, "collapsed": True}]}))
    grouped = [(lvl, hidden) for r, lvl, hidden in rows if r in (3, 4, 5)]
    assert grouped == [(1, True)] * 3


def test_row_group_works_without_dedupe_strings(tmp_path):
    """It must not need the caller to know about the constant-memory swap."""
    assert "outlineLevel" in sheet_xml(_write(tmp_path, {"rows": [{"from": 1, "to": 2}]}))


def test_nested_row_groups_raise_the_level(tmp_path):
    path = _write(tmp_path, {"rows": [{"from": 1, "to": 4}, {"from": 2, "to": 3}]})
    levels = {r: lvl for r, lvl, _ in _rows(path)}
    assert levels.get(2) == 1
    assert levels.get(3) == 2


def test_row_group_keeps_constant_memory(tmp_path):
    """Inline strings are what the constant-memory writer produces."""
    assert 't="inlineStr"' in sheet_xml(_write(tmp_path, {"rows": [{"from": 1, "to": 2}]}))


def _row_tags(path):
    """Every row element's attributes, spans aside, in order."""
    out = []
    for tag in re.findall(r"<row [^>]*>", sheet_xml(path)):
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', tag))
        attrs.pop("spans", None)
        out.append(attrs)
    return out


@pytest.mark.parametrize(
    "spec",
    [
        {"rows": [{"from": 2, "to": 3, "collapsed": True}]},
        {"rows": [{"from": 1, "to": 9, "collapsed": True}]},
        {"rows": [{"from": 0, "to": 1}]},
        {
            "rows": [
                {"from": 1, "to": 3, "collapsed": True},
                {"from": 2, "to": 2, "collapsed": True},
            ]
        },
        {"rows": [{"from": 1, "to": 2, "collapsed": True}], "symbols_above": True},
    ],
    ids=["to the last row", "past the data", "over the header", "nested", "symbols above"],
)
def test_row_groups_match_the_buffered_writer(tmp_path, spec, capfd):
    """Constant memory used to drop the outline level. Now the row elements
    must come out exactly as the buffered writer, which never had that bug,
    writes them, and with nothing printed."""
    (tmp_path / "c").mkdir()
    (tmp_path / "b").mkdir()
    constant = _write(tmp_path / "c", spec)
    buffered = _write(tmp_path / "b", spec, dedupe_strings=True)
    assert _row_tags(constant) == _row_tags(buffered)
    assert capfd.readouterr().err == ""


@pytest.mark.parametrize("dedupe", [False, True], ids=["constant", "buffered"])
def test_one_level_groups_set_the_sheet_outline_level(tmp_path, dedupe):
    """Excel sizes the +/- gutter from sheetFormatPr, which the crate left out
    for a one-level group."""
    spec = {
        "rows": [{"from": 2, "to": 4, "collapsed": True}],
        "columns": [{"from": "q1", "to": "q2", "collapsed": True}],
    }
    xml = sheet_xml(_write(tmp_path, spec, dedupe_strings=dedupe))
    fmt = re.search(r"<sheetFormatPr [^>]*>", xml).group(0)
    assert 'outlineLevelRow="1"' in fmt and 'outlineLevelCol="1"' in fmt


def test_row_and_column_options_set_elsewhere_still_win(tmp_path):
    from rustpy_xlsxwriter import Format

    path = _write(
        tmp_path,
        {"rows": [{"from": 2, "to": 5}], "columns": [{"from": "q1", "to": "total"}]},
        row_heights={3: 30, 4: 0},
        row_formats={5: Format().set_bold()},
        column_widths={"q2": 20},
        column_formats={"total": Format().set_bold()},
    )
    # Sheet row numbers are the indices plus one.
    tags = {int(t["r"]): t for t in _row_tags(path)}
    assert tags[4]["ht"] == "30" and tags[4]["outlineLevel"] == "1"
    assert tags[5]["hidden"] == "1" and tags[5]["outlineLevel"] == "1"
    assert "s" in tags[6] and "ht" not in tags[6]
    assert tags[3] == {"r": "3", "outlineLevel": "1"}
    cols = re.findall(r"<col [^>]*>", sheet_xml(path))
    by_min = {re.search(r'min="(\d+)"', c).group(1): c for c in cols}
    assert 'width="9.140625"' in by_min["2"] and "customWidth" not in by_min["2"]
    assert 'width="20.7109375"' in by_min["3"]
    assert "style=" in by_min["4"] and "customWidth" not in by_min["4"]
    assert all('outlineLevel="1"' in c for c in cols)


def test_rows_that_are_not_a_list_raise_naming_the_key(tmp_path):
    with pytest.raises(ValueError, match="outline: 'rows' must be a list of groups"):
        _write(tmp_path, {"rows": 5})
    with pytest.raises(ValueError, match="outline: 'columns' must be a list of groups"):
        _write(tmp_path, {"columns": 5})
    # A dict iterates its keys, which once read as groups named "from" and "to".
    with pytest.raises(ValueError, match="outline: 'rows' must be a list of groups"):
        _write(tmp_path, {"rows": {"from": 1, "to": 2}})


def test_reversed_row_bounds_raise(tmp_path):
    with pytest.raises(ValueError, match="row group 'from' \\(4\\) is after 'to' \\(2\\)"):
        _write(tmp_path, {"rows": [{"from": 4, "to": 2}]})


# --- columns ----------------------------------------------------------------


def test_column_group_by_header_name(tmp_path):
    """q1 and q2 are the second and third columns."""
    assert _cols(_write(tmp_path, {"columns": [{"from": "q1", "to": "q2"}]})) == [("2", "3", "1")]


def test_column_group_collapsed(tmp_path):
    path = _write(tmp_path, {"columns": [{"from": "q1", "to": "q2", "collapsed": True}]})
    assert _cols(path) == [("2", "3", "1")]
    assert 'hidden="1"' in sheet_xml(path)


def test_column_group_keeps_constant_memory(tmp_path):
    """Only row groups pay the buffering cost."""
    path = _write(tmp_path, {"columns": [{"from": "q1", "to": "q2"}]})
    assert _cols(path)


@pytest.mark.parametrize("buffered", [False, True])
def test_autofit_still_fits_grouped_columns(tmp_path, buffered):
    """The default width that gives a group its level once stopped autofit
    from narrowing the column, since autofit only widens a set width."""
    from rustpy_xlsxwriter import Format

    rows = [{"a": 1, "b": 2, "c": "x", "d": 4}]
    path = _write(
        tmp_path,
        {"columns": [{"from": "a", "to": "d"}]},
        rows=rows,
        autofit=True,
        dedupe_strings=buffered,
        column_widths={"c": 20},
        column_formats={"d": Format().set_bold()},
    )
    pattern = r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"[^>]*outlineLevel="1"'
    cols = {
        col: float(width)
        for lo, hi, width in re.findall(pattern, sheet_xml(path))
        for col in range(int(lo), int(hi) + 1)
    }
    # The default is 9.140625; a one-digit column autofits far below it.
    assert set(cols) == {1, 2, 3, 4}
    assert cols[1] < 3 and cols[2] < 3
    assert cols[3] == 20.7109375
    # A column format sets the width autofit can only widen, group or not.
    assert cols[4] == 9.140625


@pytest.mark.parametrize("buffered", [False, True])
def test_autofit_fits_the_column_after_a_collapsed_group(tmp_path, buffered):
    """The crate marks that column with a default-width entry of its own,
    which autofit would only ever widen."""
    rows = [{"a": 1, "b": 2, "c": 3, "d": 4}]
    cols = r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"'
    plain = re.findall(
        cols, sheet_xml(_write(tmp_path, None, rows=rows, autofit=True, dedupe_strings=buffered))
    )
    path = _write(
        tmp_path,
        {"columns": [{"from": "b", "to": "b", "collapsed": True}]},
        rows=rows,
        autofit=True,
        dedupe_strings=buffered,
    )
    xml = sheet_xml(path)
    widths = {col: w for lo, hi, w in re.findall(cols, xml) for col in range(int(lo), int(hi) + 1)}
    assert widths == {col: w for lo, hi, w in plain for col in range(int(lo), int(hi) + 1)}
    assert re.search(r'<col min="3" max="3" [^>]*collapsed="1"', xml)


def test_unknown_column_warns_and_is_skipped(tmp_path):
    with pytest.warns(
        UserWarning,
        match="outline on sheet 'Sheet1': group 'nope'..'q2': unknown column 'nope', skipped",
    ):
        path = _write(tmp_path, {"columns": [{"from": "nope", "to": "q2"}]})
    assert _cols(path) == []


def test_columns_out_of_order_raise(tmp_path):
    with pytest.raises(ValueError, match="'total' comes after 'q1' in the data"):
        _write(tmp_path, {"columns": [{"from": "total", "to": "q1"}]})


# --- symbols and validation -------------------------------------------------


def test_symbols_above(tmp_path):
    path = _write(tmp_path, {"rows": [{"from": 1, "to": 2}], "symbols_above": True})
    assert 'summaryBelow="0"' in sheet_xml(path)


def test_symbols_to_left(tmp_path):
    path = _write(tmp_path, {"columns": [{"from": "q1", "to": "q2"}], "symbols_to_left": True})
    assert 'summaryRight="0"' in sheet_xml(path)


def test_unknown_key_raises(tmp_path):
    with pytest.raises(ValueError, match="outline: unknown key 'row'"):
        _write(tmp_path, {"row": [{"from": 1, "to": 2}]})


def test_unknown_key_inside_a_group_raises(tmp_path):
    with pytest.raises(ValueError, match="outline: a 'rows' group: unknown key 'start'"):
        _write(tmp_path, {"rows": [{"start": 1, "to": 2}]})


def test_group_needs_both_bounds(tmp_path):
    with pytest.raises(ValueError, match="a 'rows' group needs 'to'"):
        _write(tmp_path, {"rows": [{"from": 1}]})


def test_group_must_be_a_dict(tmp_path):
    with pytest.raises(ValueError, match="every 'rows' group must be a dict"):
        _write(tmp_path, {"rows": [(1, 2)]})


def test_must_be_a_dict(tmp_path):
    with pytest.raises(ValueError, match="outline must be a dict"):
        _write(tmp_path, ["rows"])


# --- every entry point ------------------------------------------------------


def test_multi_sheet_is_keyed_by_sheet_name(tmp_path):
    path = tmp_path / "multi.xlsx"
    write_worksheets(
        [("A", ROWS), ("B", ROWS)],
        str(path),
        outline={"A": {"rows": [{"from": 1, "to": 2}]}},
    )
    book = zipfile.ZipFile(path)
    assert "outlineLevel" in book.read("xl/worksheets/sheet1.xml").decode()
    assert "outlineLevel" not in book.read("xl/worksheets/sheet2.xml").decode()


def test_builder(tmp_path):
    path = tmp_path / "b.xlsx"
    FastExcel(path).sheet("S", ROWS, outline={"columns": [{"from": "q1", "to": "q2"}]}).save()
    assert _cols(path) == [("2", "3", "1")]
