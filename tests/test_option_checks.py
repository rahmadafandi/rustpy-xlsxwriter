"""Checks shared by the option parsers: row placeholders in rule formulas,
bools passed as numbers, per-type rule keys, and the rules applied to a sheet
with no data rows.
"""

import io
import re
import warnings
import zipfile

import pytest

from rustpy_xlsxwriter import write_worksheet

ROWS = [{"a": 1, "b": 2.5, "c": "x"}, {"a": 3, "b": 4.5, "c": "y"}]
PNG = (
    b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06"
    b"\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\rIDATx\x9cc\xf8\x0f\x00\x00\x01\x01"
    b"\x00\x05\x18\xd8N\x00\x00\x00\x00IEND\xaeB`\x82"
)


def _write(rows=ROWS, **kwargs):
    buf = io.BytesIO()
    write_worksheet(rows, buf, **kwargs)
    return zipfile.ZipFile(io.BytesIO(buf.getvalue()))


def _sheet(z):
    return z.read("xl/worksheets/sheet1.xml").decode()


# --- placeholders -------------------------------------------------------------


def test_conditional_format_row_placeholder_is_the_first_data_row():
    rule = {"type": "formula", "value": "=$A{row}>1"}
    xml = _sheet(_write(header_row=2, conditional_formats={"a": rule}))
    assert '<conditionalFormatting sqref="A4:A5">' in xml
    assert "<formula>$A4&gt;1</formula>" in xml


def test_data_validation_row_placeholder_is_the_first_data_row():
    rule = {"type": "custom", "formula": "=$A{first}>0", "input_title": "t"}
    xml = _sheet(_write(header_row=2, data_validations={"a": rule}))
    assert 'type="custom"' in xml
    assert "<formula1>$A4&gt;0</formula1>" in xml
    assert 'promptTitle="t"' in xml


@pytest.mark.parametrize(
    "kwargs, match",
    [
        (
            {"conditional_formats": {"a": {"type": "formula", "value": "=A{foo}>1"}}},
            r"conditional_formats: unknown placeholder '\{foo\}'.*\(column 'a'\)",
        ),
        (
            {"data_validations": {"a": {"type": "custom", "formula": "=A{last}>1"}}},
            r"data_validations: unknown placeholder '\{last\}'.*\(column 'a'\)",
        ),
        (
            {"totals_row": {"a": "=A{row}"}},
            r"totals_row\['a'\]: unknown placeholder '\{row\}'",
        ),
        (
            {"formula_columns": {"d": "=A{rwo}*2"}},
            r"formula_columns\['d'\]: unknown placeholder '\{rwo\}'",
        ),
    ],
)
def test_an_unknown_placeholder_is_refused(kwargs, match):
    with pytest.raises(ValueError, match=match):
        _write(**kwargs)


def test_array_constants_and_quoted_braces_are_not_placeholders():
    xml = _sheet(_write(formula_columns={"d": '=SUM({1,2})&"{foo}"&{TRUE}&A{row}'}))
    assert '<f>SUM({1,2})&amp;"{foo}"&amp;{TRUE}&amp;A2</f>' in xml


def test_unclosed_parentheses_are_spelled_right():
    with pytest.raises(ValueError, match="2 parentheses are left unclosed"):
        _write(formula_columns={"d": "=SUM((A{row}"})


# --- totals under an autofilter ---------------------------------------------


def test_totals_without_autofilter_stay_plain():
    xml = _sheet(_write(totals_row={"a": "sum", "b": "mean"}))
    assert "<f>SUM(A2:A3)</f>" in xml
    assert "<f>AVERAGE(B2:B3)</f>" in xml


def test_totals_under_autofilter_skip_hidden_rows():
    xml = _sheet(_write(autofilter=True, totals_row={"a": "sum", "b": "mean"}))
    assert "<f>SUBTOTAL(109,A2:A3)</f>" in xml
    assert "<f>SUBTOTAL(101,B2:B3)</f>" in xml


# --- bools are not numbers ----------------------------------------------------


@pytest.mark.parametrize(
    "kwargs, match",
    [
        ({"charts": [{"type": "line", "series": ["a"], "row": True}]}, r"charts\[0\]: 'row'"),
        ({"charts": [{"type": "line", "series": ["a"], "style": True}]}, r"charts\[0\]: 'style'"),
        ({"charts": [{"type": "line", "series": ["a"], "width": True}]}, r"charts\[0\]: 'width'"),
        ({"images": [{"data": PNG, "scale": True}]}, r"images\[0\]: 'scale'"),
        ({"images": [{"data": PNG, "col": False}]}, r"images\[0\]: 'col'"),
        ({"sparklines": {"c": {"from": "a", "to": "b", "style": True}}}, "'style'"),
        ({"textboxes": [{"text": "t", "font_size": True}]}, "'font_size'"),
        ({"buttons": [{"macro": "m", "height": True}]}, "'height'"),
        ({"outline": {"rows": [{"from": True, "to": 2}]}}, "outline: 'from'"),
        ({"page_setup": {"margins": {"left": True}}}, "'margins.left'"),
        ({"page_setup": {"repeat_rows": True}}, "'repeat_rows'"),
        ({"page_setup": {"repeat_columns": (0, True)}}, "'repeat_columns'"),
        ({"page_setup": {"scale": True}}, "'scale'"),
        ({"page_setup": {"paper_size": True}}, "'paper_size'"),
        ({"page_setup": {"fit_to_pages": (1, False)}}, "'fit_to_pages'"),
        ({"page_setup": {"print_area": (0, 0, True, 1)}}, "'print_area'"),
        ({"page_setup": {"first_page_number": True}}, "'first_page_number'"),
        ({"sheet_view": {"zoom": True}}, "'zoom'"),
        ({"notes": {"a": {"text": "t", "width": True}}}, "'width'"),
    ],
)
def test_a_bool_is_not_a_number(kwargs, match):
    with pytest.raises(ValueError, match=match + ".*has the wrong type: expected a number"):
        _write(**kwargs)


# --- data validation keys per type -----------------------------------------


@pytest.mark.parametrize(
    "rule, key",
    [
        ({"type": "list", "values": ["x"], "min": 1}, "min"),
        ({"type": "list", "values": ["x"], "criteria": ">"}, "criteria"),
        ({"type": "any", "criteria": ">", "value": 5}, "criteria"),
        ({"type": "any", "error_title": "e"}, "error_title"),
        ({"type": "decimal", "criteria": ">", "value": 1, "values": ["x"]}, "values"),
        ({"type": "custom", "formula": "=A2>0", "show_dropdown": True}, "show_dropdown"),
    ],
)
def test_a_validation_key_its_type_does_not_read_is_refused(rule, key):
    an = "an" if rule["type"] == "any" else "a"
    with pytest.raises(ValueError, match=f"{an} '{rule['type']}' rule does not use '{key}'"):
        _write(data_validations={"a": rule})


def test_a_long_validation_list_is_refused_without_echoing_it():
    values = [f"value{i:03}" for i in range(40)]
    with pytest.raises(ValueError) as err:
        _write(data_validations={"c": {"type": "list", "values": values}})
    assert "past the 255 Excel allows" in str(err.value)
    assert "value039" not in str(err.value)


def test_a_list_at_the_limit_is_accepted():
    values = ["x" * 127, "y" * 127]  # 255 with the comma
    _write(data_validations={"c": {"type": "list", "values": values}})


@pytest.mark.parametrize(
    "key, limit", [("input_title", 32), ("error_title", 32), ("input_message", 255)]
)
def test_validation_text_past_excels_limit_names_the_key(key, limit):
    rule = {"type": "list", "values": ["x"], key: "t" * (limit + 1)}
    with pytest.raises(ValueError, match=f"data_validations: '{key}' is {limit + 1} characters"):
        _write(data_validations={"c": rule})


# --- criteria spellings -------------------------------------------------------


@pytest.mark.parametrize(
    "word, symbol",
    [
        ("greater_than_or_equal_to", "greaterThanOrEqual"),
        ("less_than_or_equal_to", "lessThanOrEqual"),
    ],
)
def test_word_forms_of_the_inclusive_comparisons(word, symbol):
    xml = _sheet(
        _write(
            conditional_formats={"a": {"type": "cell", "criteria": word, "value": 2}},
            data_validations={"b": {"type": "decimal", "criteria": word, "value": 2}},
        )
    )
    assert f'operator="{symbol}"' in xml
    assert f'operator="{symbol}"' in xml.split("<dataValidations")[1]


def test_word_forms_in_an_autofilter():
    xml = _sheet(_write(autofilter={"a": {"criteria": "greater_than_or_equal_to", "value": 2}}))
    assert 'operator="greaterThanOrEqual"' in xml


# --- autofilter value lists ---------------------------------------------------


def test_an_autofilter_tuple_is_a_value_list():
    xml = _sheet(_write(autofilter={"c": ("x",)}))
    assert '<filter val="x"/>' in xml


def test_an_autofilter_string_is_not_a_value_list():
    with pytest.raises(ValueError, match="must be a list of values or a condition dict"):
        _write(autofilter={"c": "x"})


# --- buttons ------------------------------------------------------------------


@pytest.mark.parametrize("name", ["", "  "])
def test_an_empty_macro_name_is_refused(name):
    with pytest.raises(ValueError, match=r"buttons\[0\]: 'macro' is empty"):
        _write(buttons=[{"macro": name}])


# --- no data rows -------------------------------------------------------------


def _warnings(**kwargs):
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        _write(rows=[], columns=["a"], **kwargs)
    return [str(w.message) for w in caught]


@pytest.mark.parametrize(
    "kwargs, prefix",
    [
        ({"conditional_formats": {"zz": {"type": "blank"}}}, "conditional_formats"),
        ({"data_validations": {"zz": {"type": "any"}}}, "data_validations"),
        ({"ignore_errors": ["zz"]}, "ignore_errors"),
    ],
)
def test_no_data_rows_still_checks_the_column(kwargs, prefix):
    assert f"{prefix} on sheet 'Sheet1': unknown column 'zz', skipped" in _warnings(**kwargs)


def test_no_data_rows_warns_for_a_chart():
    caught = _warnings(charts=[{"type": "line", "series": ["a"]}])
    assert any(re.search(r"charts\[0\].*no data rows", w) for w in caught)
