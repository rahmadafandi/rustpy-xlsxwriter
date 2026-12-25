"""Placeholders, numeric option types, per-sheet warnings and option edge cases."""

import re
import warnings
import zipfile

import pytest
from conftest import sheet_xml

from rustpy_xlsxwriter import write_worksheet, write_worksheets

ROWS = [{"a": 1, "b": 2}, {"a": 3, "b": 4}]


# --- placeholders ------------------------------------------------------------


def test_placeholder_inside_string_literal_is_left_alone(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), formula_columns={"c": '=IF(A{row}>0,"{row}","")'})
    assert re.findall(r"<f>[^<]*</f>", sheet_xml(p))[0] == '<f>IF(A2&gt;0,"{row}","")</f>'


def test_last_inside_string_literal_is_not_refused(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), formula_columns={"c": '=A{row}&"{last}"'})
    assert '<f>A2&amp;"{last}"</f>' in sheet_xml(p)


@pytest.mark.parametrize(
    "formula, written",
    [("='{x} data'!A{row}", "'{x} data'!A2"), ("=[@[{x}]]&A{row}", "[@[{x}]]&amp;A2")],
)
def test_braces_in_sheet_names_and_structured_refs_are_text(tmp_path, formula, written):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), formula_columns={"c": formula})
    assert re.findall(r"<f>([^<]*)</f>", sheet_xml(p))[0] == written


def test_double_quote_inside_sheet_name_does_not_hide_placeholder(tmp_path):
    with pytest.raises(ValueError, match=r"unknown placeholder '\{foo\}'"):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), formula_columns={"c": "='a\"b'!A1+{foo}"})


def test_cf_and_dv_formulas_keep_literal_placeholders(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(
        ROWS,
        str(p),
        conditional_formats={"a": {"type": "formula", "value": '=$A{row}="{row}"'}},
        data_validations={"b": {"type": "custom", "formula": '=B{row}<>"{first}"'}},
    )
    xml = sheet_xml(p)
    assert '<formula>$A2="{row}"</formula>' in xml
    assert '<formula1>B2&lt;&gt;"{first}"</formula1>' in xml


def test_totals_formula_keeps_literal_placeholders(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), totals_row={"a": '=SUM({col}{first}:{col}{last})&"{col}"'})
    assert '<f>SUM(A2:A3)&amp;"{col}"</f>' in sheet_xml(p)


def test_icon_set_formula_thresholds_fill_row_placeholders(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(
        ROWS,
        str(p),
        conditional_formats={
            "a": {
                "type": "icon_set",
                "icons": "3_arrows",
                "threshold_type": "formula",
                "thresholds": ["=$B{row}", "=$B{first}+1"],
            }
        },
    )
    vals = re.findall(r'<cfvo type="formula" val="([^"]*)"', sheet_xml(p))
    assert vals == ["$B2", "$B2+1"]


def test_icon_set_formula_threshold_refuses_unknown_placeholder(tmp_path):
    with pytest.raises(ValueError, match=r"unknown placeholder '\{zzz\}'"):
        write_worksheet(
            ROWS,
            str(tmp_path / "o.xlsx"),
            conditional_formats={
                "a": {
                    "type": "icon_set",
                    "icons": "3_arrows",
                    "threshold_type": "formula",
                    "thresholds": ["=$B{zzz}", "=1"],
                }
            },
        )


# --- a bool is never a number ------------------------------------------------


@pytest.mark.parametrize(
    "kw",
    [
        {"sheet_view": {"zoom": "np"}},
        {"page_setup": {"scale": "np"}},
        {"conditional_formats": {"a": {"type": "top", "value": "np"}}},
        {"data_validations": {"a": {"type": "decimal", "criteria": ">", "value": "np"}}},
    ],
)
def test_numpy_bool_is_not_a_number(tmp_path, kw):
    np = pytest.importorskip("numpy")

    def swap(d):
        return {
            k: (np.True_ if v == "np" else swap(v) if isinstance(v, dict) else v)
            for k, v in d.items()
        }

    with pytest.raises(ValueError, match="expected a number"):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), **swap(kw))


def test_freeze_panes_refuses_bool(tmp_path):
    with pytest.raises(ValueError, match=r"freeze_panes\['general'\]: 'row' has the wrong type"):
        write_worksheets(
            [("S", ROWS)], str(tmp_path / "o.xlsx"), freeze_panes={"general": {"row": True}}
        )


@pytest.mark.parametrize(
    ("kw", "message"),
    [
        (
            {"header_row": 3, "merge_ranges": [(0, True, 0, 1, "x")]},
            "'first_col' has the wrong type",
        ),
        ({"row_heights": {True: 20}}, "row_heights: row index must be"),
        ({"row_heights": {0: True}}, r"row_heights\[0\] must be a number"),
        ({"row_formats": {False: None}}, "row_formats: row index must be"),
    ],
)
def test_row_layout_refuses_bool(tmp_path, kw, message):
    with pytest.raises(ValueError, match=message):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), **kw)


def test_merge_ranges_accepts_a_tuple_of_lists(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), header_row=2, merge_ranges=([0, 0, 0, 1, "x"],))
    assert '<mergeCell ref="A1:B1"/>' in sheet_xml(p)


# --- defined names -----------------------------------------------------------


@pytest.mark.parametrize(
    ("names", "message"),
    [
        ({"x": ""}, r"defined_names\['x'\]: the formula looks malformed: it is empty"),
        ({"x": "=SUM(A1"}, r"defined_names\['x'\]: the formula looks malformed"),
        ({"Nope!x": "=A1"}, r"defined_names\['Nope!x'\]: the scope names sheet 'Nope'"),
    ],
)
def test_defined_names_are_checked(tmp_path, names, message):
    with pytest.raises(ValueError, match=message):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), defined_names=names)


def test_defined_name_scoped_to_a_quoted_sheet(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), sheet_name="It's", defined_names={"'It''s'!x": "=A1"})
    assert 'localSheetId="0">' in sheet_xml(p, "xl/workbook.xml")


# --- per-sheet warnings ------------------------------------------------------


def _caught(fn, *args, **kwargs):
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        fn(*args, **kwargs)
    return [str(w.message) for w in caught]


@pytest.mark.parametrize(
    ("kw", "prefix"),
    [
        ({"data_validations": {"S": {"zz": {"type": "any"}}}}, "data_validations"),
        ({"conditional_formats": {"S": {"zz": {"type": "blank"}}}}, "conditional_formats"),
        ({"ignore_errors": {"S": ["zz"]}}, "ignore_errors"),
        ({"autofilter": {"S": {"zz": [1]}}}, "autofilter"),
        ({"totals_row": {"S": {"zz": "sum"}}}, "totals_row"),
        (
            {"outline": {"S": {"columns": [{"from": "zz", "to": "a"}]}}},
            "outline",
        ),
    ],
)
def test_write_worksheets_unknown_column_names_the_sheet(tmp_path, kw, prefix):
    msgs = _caught(write_worksheets, [("S", ROWS)], str(tmp_path / "o.xlsx"), **kw)
    assert any(m.startswith(f"{prefix} on sheet 'S'") and "'zz'" in m for m in msgs), msgs


def test_sparkline_missing_column_warns_once(tmp_path):
    msgs = _caught(
        write_worksheet,
        ROWS,
        str(tmp_path / "o.xlsx"),
        sparklines={"zz": {"from": "zz", "to": "b"}},
    )
    assert len([m for m in msgs if "unknown column 'zz'" in m]) == 1, msgs


# --- page setup --------------------------------------------------------------


@pytest.mark.parametrize("text", ["&L&G", "&C&[Picture]"])
def test_header_picture_code_is_refused(tmp_path, text):
    with pytest.raises(ValueError, match="page_setup: 'footer' has a picture code"):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), page_setup={"footer": text})


def test_escaped_ampersand_before_g_is_text(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), page_setup={"header": "&LR&&G"})
    assert "R&amp;&amp;G" in sheet_xml(p)


def test_first_page_number_zero_is_refused(tmp_path):
    with pytest.raises(ValueError, match="'first_page_number' must be 1 or more"):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), page_setup={"first_page_number": 0})


def test_page_setup_accepts_lists(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(
        ROWS,
        str(p),
        page_setup={"print_area": [0, 0, 5, 1], "repeat_rows": [0, 1], "repeat_columns": [0, 1]},
    )
    wb = sheet_xml(p, "xl/workbook.xml")
    assert "Sheet1!$A$1:$B$6" in wb and "Sheet1!$1:$2" in wb and "Sheet1!$A:$B" in wb
    write_worksheet(ROWS, str(p), page_setup={"fit_to_pages": [1, 0]})
    assert '<pageSetup fitToHeight="0"' in sheet_xml(p)


# --- charts ------------------------------------------------------------------


@pytest.mark.parametrize("kind", ["pie", "doughnut"])
@pytest.mark.parametrize("key", ["x_axis", "y_axis"])
def test_axis_title_on_pie_is_refused(tmp_path, kind, key):
    with pytest.raises(ValueError, match=f"has no axes, so '{key}'"):
        write_worksheet(
            ROWS, str(tmp_path / "o.xlsx"), charts=[{"type": kind, "series": ["a"], key: "X"}]
        )


def test_empty_chart_title_is_refused(tmp_path):
    with pytest.raises(ValueError, match=r"charts\[0\]: 'title' is empty"):
        write_worksheet(
            ROWS, str(tmp_path / "o.xlsx"), charts=[{"type": "line", "series": ["a"], "title": ""}]
        )


def test_chartsheet_unknown_key_lists_chartsheet_keys(tmp_path):
    with pytest.raises(ValueError) as err:
        write_worksheets(
            [("S", ROWS)],
            str(tmp_path / "o.xlsx"),
            chartsheets={"CS": {"source": "S", "type": "line", "series": ["a"], "bogus": 1}},
        )
    msg = str(err.value)
    assert "unknown key 'bogus'" in msg and "source, position" in msg and "row" not in msg


# --- message style -----------------------------------------------------------


@pytest.mark.parametrize(
    ("kw", "message"),
    [
        ({"autofilter": {1: [1]}}, "autofilter: keys must be strings, not 1"),
        ({"totals_row": {1: "sum"}}, "totals_row: keys must be strings, not 1"),
        ({"formula_columns": {1: "=A1"}}, "formula_columns: keys must be strings, not 1"),
        (
            {"data_validations": {"a": {"values": ["x"]}}},
            "data_validations: every rule needs 'type'",
        ),
        (
            {"conditional_formats": {"a": {"value": 1}}},
            "conditional_formats: every rule needs 'type'",
        ),
        (
            {"data_validations": {"a": {"type": "any", "criteria": ">"}}},
            "an 'any' rule does not use 'criteria'",
        ),
    ],
)
def test_option_messages(tmp_path, kw, message):
    with pytest.raises(ValueError, match=re.escape(message)):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), **kw)


# --- notes -------------------------------------------------------------------


@pytest.mark.parametrize("note", ["", {"text": ""}])
def test_empty_header_note_is_skipped(tmp_path, note):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), notes={"a": note})
    assert not any("comments" in n for n in zipfile.ZipFile(p).namelist())


@pytest.mark.parametrize("note", ["x" * 40000, {"text": "x" * 40000}])
def test_overlong_header_note_names_the_note(tmp_path, note):
    with pytest.raises(ValueError, match=r"notes\['a'\]: the note is 40000 characters"):
        write_worksheet(ROWS, str(tmp_path / "o.xlsx"), notes={"a": note})
