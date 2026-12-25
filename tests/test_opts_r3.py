"""Round 3 option fixes: formula structure, placeholders, defined names, images,
conditional formats, totals on date columns, wrong-type wording, numpy flags."""

import datetime as dt
import io
import re
import struct
import zipfile
import zlib

import numpy as np
import pytest

from rustpy_xlsxwriter import write_worksheet

ROWS = [{"a": 1, "b": 2}, {"a": 3, "b": 4}]


def _zip(**kw):
    out = io.BytesIO()
    write_worksheet(kw.pop("rows", ROWS), out, **kw)
    return zipfile.ZipFile(out)


def _png(w, h):
    raw = b"".join(b"\x00" + b"\x00\x00\x00" * w for _ in range(h))

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))

    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


# --- images fit_to_cell reads column_widths as apply_column_widths does -------


@pytest.mark.parametrize("widths", [[None, 5], (None, 5), (10, 20), {"a": 10}])
def test_fit_to_cell_reads_every_column_widths_shape(widths):
    _zip(images=[{"data": _png(4, 4), "fit_to_cell": True}], column_widths=widths)


@pytest.mark.parametrize("widths", [[0], (0,), {"a": 0}])
def test_fit_to_cell_refuses_a_zero_width_column_however_given(widths):
    with pytest.raises(ValueError, match=r"images\[0\].*column is hidden or 0 wide"):
        _zip(images=[{"data": _png(4, 4), "fit_to_cell": True}], column_widths=widths)


# --- formula structure ----------------------------------------------------------


@pytest.mark.parametrize(
    ("formula", "problem"),
    [
        ("=Table1[a", "a bracket is left open"),
        ("=SUM(Table1[a)", "a bracket is left open"),
        ("=A{row}*{1,2", "a brace is left open"),
        ("=A{row}*1,2}", "it closes a brace that was never opened"),
    ],
)
def test_unbalanced_brackets_and_braces_are_refused(formula, problem):
    with pytest.raises(ValueError, match=re.escape(problem)):
        _zip(formula_columns={"c": formula})


@pytest.mark.parametrize(
    "formula", ["=A{row}*{1,2}", "=Table1[[#This Row],[a]]+{row}", '="{"&A{row}']
)
def test_balanced_brackets_and_braces_pass(formula):
    _zip(formula_columns={"c": formula})


# --- placeholders where none are filled -----------------------------------------


def test_defined_name_refuses_a_placeholder():
    with pytest.raises(
        ValueError,
        match=r"defined_names\['x'\]: placeholder '\{row\}' is not filled here; "
        r"placeholders are filled only in formula_columns",
    ):
        _zip(defined_names={"x": "=Sheet1!$A$1+{row}"})


def test_defined_name_keeps_an_array_constant():
    _zip(defined_names={"x": "={1,2}"})


# --- defined names that clash ignoring case -------------------------------------


@pytest.mark.parametrize(
    "names",
    [
        {"Total": "=Sheet1!$A$1", "total": "=Sheet1!$A$2"},
        {"Sheet1!x": "=Sheet1!$A$1", "'Sheet1'!X": "=Sheet1!$A$2"},
    ],
)
def test_defined_names_clashing_in_one_scope_are_refused(names):
    second = list(names)[1]
    with pytest.raises(
        ValueError, match=rf"defined_names\['{re.escape(second)}'\]: .* already defines"
    ):
        _zip(defined_names=names)


def test_same_name_in_different_scopes_is_kept():
    z = _zip(defined_names={"Sheet1!x": "=Sheet1!$A$1", "x": "=Sheet1!$A$2"})
    assert z.read("xl/workbook.xml").decode().count('<definedName name="x"') == 2


# --- conditional format ranges --------------------------------------------------


@pytest.mark.parametrize("criteria", ["between", "not_between"])
def test_cf_cell_rule_with_min_above_max_is_refused(criteria):
    with pytest.raises(ValueError, match=r"'min' \(2\) of a 'cell' rule is above 'max' \(1\)"):
        _zip(conditional_formats={"a": {"type": "cell", "criteria": criteria, "min": 2, "max": 1}})


# --- totals on a date column ----------------------------------------------------

DATES = [{"d": dt.datetime(2024, 1, 1)}, {"d": dt.datetime(2024, 1, 2)}]


def _totals_format(aggregate):
    """The number format code of the totals cell under a datetime column."""
    z = _zip(rows=DATES, totals_row={"d": aggregate})
    sheet = z.read("xl/worksheets/sheet1.xml").decode()
    style = int(re.search(r'<c r="A4" s="(\d+)"', sheet).group(1))
    styles = z.read("xl/styles.xml").decode()
    xfs = re.findall(r"<xf [^>]*>", re.search(r"<cellXfs.*?</cellXfs>", styles).group(0))
    fmt_id = re.search(r'numFmtId="(\d+)"', xfs[style]).group(1)
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    return codes.get(fmt_id, "General" if fmt_id == "0" else fmt_id)


@pytest.mark.xfail(
    strict=True,
    reason="needs worksheet.rs to call SheetLayout::apply_totals_with with the DateGuard",
)
@pytest.mark.parametrize("aggregate", ["count", "stdev", "product"])
def test_a_non_date_total_of_dates_is_general(aggregate):
    assert _totals_format(aggregate) == "General"


@pytest.mark.parametrize("aggregate", ["min", "max"])
def test_a_date_total_of_dates_keeps_the_column_format(aggregate):
    assert _totals_format(aggregate) == "yyyy-mm-ddThh:mm:ss"


# --- wrong-type wording ---------------------------------------------------------


@pytest.mark.parametrize(
    ("kw", "message"),
    [
        (
            {"notes": {"a": {"text": "n", "width": 1.5}}},
            "notes['a']: 'width' has the wrong type: expected an integer, not float",
        ),
        (
            {"sheet_view": {"selected": "yes"}},
            "sheet_view: 'selected' has the wrong type: expected a bool, not str",
        ),
        (
            {"charts": [{"type": "line", "series": ["a"], "legend": "x"}]},
            "charts[0]: 'legend' has the wrong type: expected a bool, not str",
        ),
        (
            {"page_setup": {"header": 5}},
            "page_setup: 'header' has the wrong type: expected a str, not int",
        ),
    ],
)
def test_wrong_types_use_the_house_wording(kw, message):
    with pytest.raises(ValueError, match=re.escape(message) + "$"):
        _zip(**kw)


# --- numpy bools as the table and autofilter flags ------------------------------


def test_numpy_true_turns_on_table_and_autofilter():
    assert any(n.startswith("xl/tables/") for n in _zip(table=np.True_).namelist())
    assert "<autoFilter" in _zip(autofilter=np.True_).read("xl/worksheets/sheet1.xml").decode()


def test_numpy_false_means_no_table():
    assert not any(n.startswith("xl/tables/") for n in _zip(table=np.False_).namelist())
