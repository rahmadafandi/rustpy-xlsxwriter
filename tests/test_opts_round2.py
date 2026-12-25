"""Placeholders, numeric option types, per-sheet warnings and option edge cases."""

import re
import warnings
import zipfile

import pytest

from rustpy_xlsxwriter import write_worksheet, write_worksheets

ROWS = [{"a": 1, "b": 2}, {"a": 3, "b": 4}]


def _xml(path, part="xl/worksheets/sheet1.xml"):
    return zipfile.ZipFile(path).read(part).decode()


# --- placeholders ------------------------------------------------------------


def test_placeholder_inside_string_literal_is_left_alone(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), formula_columns={"c": '=IF(A{row}>0,"{row}","")'})
    assert re.findall(r"<f>[^<]*</f>", _xml(p))[0] == '<f>IF(A2&gt;0,"{row}","")</f>'


def test_last_inside_string_literal_is_not_refused(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), formula_columns={"c": '=A{row}&"{last}"'})
    assert '<f>A2&amp;"{last}"</f>' in _xml(p)


@pytest.mark.parametrize(
    "formula",
    ["='{x} data'!A{row}", "=[@[{x}]]&A{row}"],
)
def test_braces_in_sheet_names_and_structured_refs_are_text(tmp_path, formula):
    write_worksheet(ROWS, str(tmp_path / "o.xlsx"), formula_columns={"c": formula})


def test_double_quote_inside_sheet_name_does_not_hide_placeholder(tmp_path):
    with pytest.raises(ValueError, match=r"unknown placeholder '\{foo\}'"):
        write_worksheet(
            ROWS, str(tmp_path / "o.xlsx"), formula_columns={"c": "='a\"b'!A1+{foo}"}
        )


def test_cf_and_dv_formulas_keep_literal_placeholders(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(
        ROWS,
        str(p),
        conditional_formats={"a": {"type": "formula", "value": '=$A{row}="{row}"'}},
        data_validations={"b": {"type": "custom", "formula": '=B{row}<>"{first}"'}},
    )
    xml = _xml(p)
    assert '<formula>$A2="{row}"</formula>' in xml
    assert '<formula1>B2&lt;&gt;"{first}"</formula1>' in xml


def test_totals_formula_keeps_literal_placeholders(tmp_path):
    p = tmp_path / "o.xlsx"
    write_worksheet(ROWS, str(p), totals_row={"a": '=SUM({col}{first}:{col}{last})&"{col}"'})
    assert '<f>SUM(A2:A3)&amp;"{col}"</f>' in _xml(p)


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
    vals = re.findall(r'<cfvo type="formula" val="([^"]*)"', _xml(p))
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
