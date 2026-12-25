"""The conditional format types added after the first nine: icon sets, blank
and error rules, formula and date rules, and the data bar's styling.

Rules still apply to a column's data rows only, so each test reads back the
range and the rule openpyxl parses. A data bar's newer settings live in an
Excel 2010 extension openpyxl drops, so those are read from the sheet XML.
"""

import io
import zipfile

import openpyxl
import pytest

from rustpy_xlsxwriter import Format, write_worksheet

ROWS = [{"score": 10, "name": "alpha"}, {"score": -20, "name": ""}, {"score": 70, "name": "c"}]


def _write(formats, rows=ROWS):
    buf = io.BytesIO()
    write_worksheet(rows, buf, conditional_formats=formats)
    buf.seek(0)
    return buf


def _rules(buf):
    ws = openpyxl.load_workbook(buf).active
    return [(str(rng.sqref), rule) for rng in ws.conditional_formatting for rule in rng.rules]


def _xml(buf):
    buf.seek(0)
    return zipfile.ZipFile(buf).read("xl/worksheets/sheet1.xml").decode()


# --- icon sets --------------------------------------------------------------


def test_icon_set_defaults():
    ((rng, rule),) = _rules(_write({"score": {"type": "icon_set", "icons": "3_arrows"}}))
    assert rng == "A2:A4"
    assert rule.type == "iconSet"
    assert rule.iconSet.iconSet == "3Arrows"
    assert [v.type for v in rule.iconSet.cfvo] == ["percent"] * 3
    assert [v.val for v in rule.iconSet.cfvo] == [0, 33, 67]


@pytest.mark.parametrize("name", ["3_flags", "3 Flags", "three_flags", "3Flags"])
def test_icon_names_are_forgiving(name):
    ((_, rule),) = _rules(_write({"score": {"type": "icon_set", "icons": name}}))
    assert rule.iconSet.iconSet == "3Flags"


def test_traffic_lights_are_excels_default_and_written_as_such():
    """The file format leaves the default set unnamed."""
    ((_, rule),) = _rules(_write({"score": {"type": "icon_set", "icons": "3_traffic_lights"}}))
    assert rule.iconSet.iconSet is None


def test_icon_set_thresholds_reverse_and_icons_only():
    ((_, rule),) = _rules(
        _write(
            {
                "score": {
                    "type": "icon_set",
                    "icons": "3_flags",
                    "thresholds": [0, 50],
                    "threshold_type": "number",
                    "reverse": True,
                    "icons_only": True,
                }
            }
        )
    )
    # The first icon is always ">= 0%", Excel's own convention; it starts nowhere.
    assert [v.type for v in rule.iconSet.cfvo] == ["percent", "num", "num"]
    assert [v.val for v in rule.iconSet.cfvo][1:] == [0, 50]
    assert rule.iconSet.reverse
    assert rule.iconSet.showValue is False


def test_five_icons_take_four_thresholds():
    ((_, rule),) = _rules(
        _write({"score": {"type": "icon_set", "icons": "5_arrows", "thresholds": [20, 40, 60, 80]}})
    )
    assert [v.val for v in rule.iconSet.cfvo] == [0, 20, 40, 60, 80]


def test_the_wrong_number_of_thresholds_is_refused():
    with pytest.raises(ValueError, match="3_arrows has 3 icons, so it takes 2 thresholds, not 3"):
        _write({"score": {"type": "icon_set", "icons": "3_arrows", "thresholds": [1, 2, 3]}})


def test_a_bool_threshold_is_refused():
    with pytest.raises(ValueError, match="'thresholds' must be numbers, not True"):
        _write(
            {
                "score": {
                    "type": "icon_set",
                    "icons": "3_arrows",
                    "thresholds": [True, 10],
                    "threshold_type": "number",
                }
            }
        )


def test_an_unknown_icon_set_is_refused():
    with pytest.raises(ValueError, match="unknown icon set '3_unicorns'"):
        _write({"score": {"type": "icon_set", "icons": "3_unicorns"}})


def test_an_icon_set_needs_icons():
    with pytest.raises(ValueError, match="'icon_set' rule needs 'icons'"):
        _write({"score": {"type": "icon_set"}})


# --- blank, error, formula, date --------------------------------------------


@pytest.mark.parametrize(
    ("kind", "excel"),
    [
        ("blank", "containsBlanks"),
        ("no_blanks", "notContainsBlanks"),
        ("error", "containsErrors"),
        ("no_errors", "notContainsErrors"),
    ],
)
def test_blank_and_error_rules(kind, excel):
    fmt = Format().set_background_color("#FFC7CE")
    ((rng, rule),) = _rules(_write({"name": {"type": kind, "format": fmt}}))
    assert rng == "B2:B4"
    assert rule.type == excel
    assert rule.dxfId is not None


def test_formula_rule():
    fmt = Format().set_bold()
    ((rng, rule),) = _rules(_write({"name": {"type": "formula", "value": "=$A2<0", "format": fmt}}))
    assert rng == "B2:B4"
    assert rule.type == "expression"
    assert rule.formula == ["$A2<0"]


def test_a_formula_rule_needs_a_formula():
    with pytest.raises(ValueError, match="'formula' rule needs 'value'"):
        _write({"name": {"type": "formula"}})


def test_date_rule():
    rows = [{"when": "2026-12-01"}]
    ((_, rule),) = _rules(
        _write(
            {"when": {"type": "date", "criteria": "last_7_days", "format": Format().set_bold()}},
            rows,
        )
    )
    assert rule.type == "timePeriod"
    assert rule.timePeriod == "last7Days"


def test_an_unknown_date_criteria_is_refused():
    with pytest.raises(ValueError, match="unknown criteria 'last_year' for a 'date' rule"):
        _write({"score": {"type": "date", "criteria": "last_year"}})


# --- data bar styling -------------------------------------------------------


def test_data_bar_styling():
    xml = _xml(
        _write(
            {
                "score": {
                    "type": "data_bar",
                    "color": "#638EC6",
                    "border_color": "#000080",
                    "negative_color": "#FF0000",
                    "negative_border_color": "#800000",
                    "axis_color": "#00FF00",
                    "axis_position": "midpoint",
                    "direction": "right_to_left",
                    "solid": True,
                }
            }
        )
    )
    assert 'gradient="0"' in xml
    assert 'direction="rightToLeft"' in xml
    assert 'axisPosition="middle"' in xml
    assert '<x14:negativeFillColor rgb="FFFF0000"' in xml
    assert '<x14:negativeBorderColor rgb="FF800000"' in xml
    assert '<x14:borderColor rgb="FF000080"' in xml
    assert '<x14:axisColor rgb="FF00FF00"' in xml


def test_data_bar_border_off_and_classic():
    xml = _xml(_write({"score": {"type": "data_bar", "border": False}}))
    assert 'border="1"' not in xml
    classic = _xml(_write({"score": {"type": "data_bar", "classic": True}}))
    assert "x14:dataBar" not in classic


def test_bad_data_bar_choices_are_refused():
    with pytest.raises(ValueError, match="unknown direction 'up'"):
        _write({"score": {"type": "data_bar", "direction": "up"}})
    with pytest.raises(ValueError, match="unknown axis_position 'left'"):
        _write({"score": {"type": "data_bar", "axis_position": "left"}})
