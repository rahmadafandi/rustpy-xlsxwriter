"""Per-column conditional formatting.

openpyxl exposes conditional formatting well enough to check both the rule and
the range it covers, and the range is the part worth checking: it is computed
from the rows actually written, so an off-by-one would shade the header or
miss the last row.

openpyxl warns that it is dropping the x14 extension when it reads a data bar
— rust_xlsxwriter writes the modern form, which openpyxl does not model. The
rule itself still reads back, so the warning is openpyxl's limit, not a flaw
in the file.
"""

import io
import zipfile

import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel, Format, write_worksheet, write_worksheets

ROWS = [{"score": 10, "name": "alpha"}, {"score": 20, "name": "beta"}]


def _sheet(tmp_path, formats, rows=None, **kwargs):
    path = tmp_path / "cf.xlsx"
    write_worksheet(
        rows if rows is not None else ROWS,
        str(path),
        conditional_formats=formats,
        **kwargs,
    )
    return openpyxl.load_workbook(path).active


def _rules(ws):
    """Every ``(range, rule)`` pair on the sheet."""
    return [(str(rng.sqref), rule) for rng in ws.conditional_formatting for rule in rng.rules]


# --- range ------------------------------------------------------------------


def test_range_covers_the_data_rows_only(tmp_path):
    """Never the header, and exactly as many rows as were written."""
    ws = _sheet(tmp_path, {"score": {"type": "data_bar"}})
    assert [rng for rng, _ in _rules(ws)] == ["A2:A3"]


def test_range_follows_header_row(tmp_path):
    ws = _sheet(tmp_path, {"score": {"type": "data_bar"}}, header_row=2)
    assert [rng for rng, _ in _rules(ws)] == ["A4:A5"]


def test_range_picks_the_named_column(tmp_path):
    ws = _sheet(tmp_path, {"name": {"type": "duplicate"}})
    assert [rng for rng, _ in _rules(ws)] == ["B2:B3"]


def test_no_data_rows_writes_no_rule(tmp_path):
    """An empty range is not a range Excel accepts."""
    ws = _sheet(tmp_path, {"score": {"type": "data_bar"}}, rows=[])
    assert _rules(ws) == []


# --- rule types -------------------------------------------------------------


def test_data_bar(tmp_path):
    ws = _sheet(tmp_path, {"score": {"type": "data_bar", "color": "#638EC6"}})
    ((_, rule),) = _rules(ws)
    assert rule.type == "dataBar"
    assert rule.dataBar.color.rgb == "FF638EC6"


def test_three_color_scale(tmp_path):
    ws = _sheet(tmp_path, {"score": {"type": "3_color_scale"}})
    ((_, rule),) = _rules(ws)
    assert rule.type == "colorScale"
    assert len(rule.colorScale.cfvo) == 3


def test_two_color_scale(tmp_path):
    ws = _sheet(tmp_path, {"score": {"type": "2_color_scale"}})
    ((_, rule),) = _rules(ws)
    assert len(rule.colorScale.cfvo) == 2


def test_cell_greater_than(tmp_path):
    ws = _sheet(
        tmp_path,
        {"score": {"type": "cell", "criteria": ">", "value": 15, "format": Format().set_bold()}},
    )
    ((_, rule),) = _rules(ws)
    assert rule.operator == "greaterThan"
    assert rule.formula == ["15"]


def test_cell_between(tmp_path):
    ws = _sheet(
        tmp_path,
        {
            "score": {
                "type": "cell",
                "criteria": "between",
                "min": 5,
                "max": 15,
                "format": Format().set_bold(),
            }
        },
    )
    ((_, rule),) = _rules(ws)
    assert rule.operator == "between"
    assert rule.formula == ["5", "15"]


def test_text_contains(tmp_path):
    ws = _sheet(
        tmp_path,
        {
            "name": {
                "type": "text",
                "criteria": "contains",
                "value": "alp",
                "format": Format().set_bold(),
            }
        },
    )
    ((_, rule),) = _rules(ws)
    assert rule.type == "containsText"
    assert rule.text == "alp"


def test_top(tmp_path):
    ws = _sheet(tmp_path, {"score": {"type": "top", "value": 1, "format": Format().set_bold()}})
    ((_, rule),) = _rules(ws)
    assert rule.type == "top10"
    assert rule.rank == 1


def test_average(tmp_path):
    ws = _sheet(
        tmp_path, {"score": {"type": "average", "criteria": "above", "format": Format().set_bold()}}
    )
    ((_, rule),) = _rules(ws)
    assert rule.type == "aboveAverage"


def test_duplicate_and_unique_differ(tmp_path):
    dup = _sheet(tmp_path, {"name": {"type": "duplicate"}})
    uniq = _sheet(tmp_path, {"name": {"type": "unique"}})
    assert _rules(dup)[0][1].type == "duplicateValues"
    assert _rules(uniq)[0][1].type == "uniqueValues"


# --- several rules ----------------------------------------------------------


def test_a_column_can_carry_several_rules(tmp_path):
    ws = _sheet(
        tmp_path,
        {
            "score": [
                {"type": "data_bar"},
                {"type": "cell", "criteria": ">", "value": 15, "format": Format().set_bold()},
            ]
        },
    )
    assert sorted(rule.type for _, rule in _rules(ws)) == ["cellIs", "dataBar"]


def test_several_columns(tmp_path):
    ws = _sheet(
        tmp_path,
        {"score": {"type": "data_bar"}, "name": {"type": "duplicate"}},
    )
    assert sorted(rng for rng, _ in _rules(ws)) == ["A2:A3", "B2:B3"]


# --- validation -------------------------------------------------------------


def test_unknown_column_warns_and_is_skipped(tmp_path):
    """A rule that cannot be placed costs shading, not the export."""
    with pytest.warns(UserWarning, match="unknown column 'nope'"):
        ws = _sheet(tmp_path, {"nope": {"type": "data_bar"}})
    assert _rules(ws) == []


def test_unknown_type_raises(tmp_path):
    with pytest.raises(ValueError, match="unknown type 'sparkline'"):
        _sheet(tmp_path, {"score": {"type": "sparkline"}})


def test_unknown_criteria_raises(tmp_path):
    with pytest.raises(ValueError, match="unknown criteria '=>'"):
        _sheet(tmp_path, {"score": {"type": "cell", "criteria": "=>", "value": 1}})


def test_missing_value_raises(tmp_path):
    with pytest.raises(ValueError, match="a 'cell' rule needs 'value'"):
        _sheet(tmp_path, {"score": {"type": "cell", "criteria": ">"}})


def test_between_needs_min_and_max(tmp_path):
    with pytest.raises(ValueError, match="a 'cell' rule needs 'max'"):
        _sheet(tmp_path, {"score": {"type": "cell", "criteria": "between", "min": 1}})


def test_missing_type_raises(tmp_path):
    with pytest.raises(ValueError, match="needs 'type'"):
        _sheet(tmp_path, {"score": {"criteria": ">"}})


def test_must_be_a_dict(tmp_path):
    with pytest.raises(ValueError, match="must be a dict keyed by column name"):
        _sheet(tmp_path, ["score"])


# --- every entry point ------------------------------------------------------


def test_multi_sheet_is_keyed_by_sheet_name(tmp_path):
    path = tmp_path / "multi.xlsx"
    write_worksheets(
        [("A", ROWS), ("B", ROWS)],
        str(path),
        conditional_formats={"A": {"score": {"type": "data_bar"}}},
    )
    book = openpyxl.load_workbook(path)
    assert len(_rules(book["A"])) == 1
    assert _rules(book["B"]) == []


def test_builder(tmp_path):
    path = tmp_path / "b.xlsx"
    FastExcel(path).sheet("S", ROWS, conditional_formats={"score": {"type": "data_bar"}}).save()
    assert len(_rules(openpyxl.load_workbook(path).active)) == 1


# --- every criteria, not just the one per type that was exercised -----------
#
# These map a string onto an enum variant and nothing else. A variant wired to
# the wrong string compiles and writes a file that is quietly wrong, so each
# needs to be seen once. Before this, four of the eight cell criteria and three
# of the four text criteria had never been executed.


@pytest.mark.parametrize(
    "criteria,operator",
    [
        ("==", "equal"),
        ("equal_to", "equal"),
        ("!=", "notEqual"),
        ("not_equal_to", "notEqual"),
        (">", "greaterThan"),
        ("greater_than", "greaterThan"),
        (">=", "greaterThanOrEqual"),
        ("<", "lessThan"),
        ("less_than", "lessThan"),
        ("<=", "lessThanOrEqual"),
    ],
)
def test_every_cell_criteria(tmp_path, criteria, operator):
    ws = _sheet(
        tmp_path,
        {
            "score": {
                "type": "cell",
                "criteria": criteria,
                "value": 15,
                "format": Format().set_bold(),
            }
        },
    )
    ((_, rule),) = _rules(ws)
    assert rule.operator == operator


def test_cell_not_between(tmp_path):
    ws = _sheet(
        tmp_path,
        {
            "score": {
                "type": "cell",
                "criteria": "not_between",
                "min": 5,
                "max": 15,
                "format": Format().set_bold(),
            }
        },
    )
    ((_, rule),) = _rules(ws)
    assert rule.operator == "notBetween"
    assert rule.formula == ["5", "15"]


@pytest.mark.parametrize(
    "criteria,kind",
    [
        ("contains", "containsText"),
        ("does_not_contain", "notContainsText"),
        ("begins_with", "beginsWith"),
        ("ends_with", "endsWith"),
    ],
)
def test_every_text_criteria(tmp_path, criteria, kind):
    ws = _sheet(
        tmp_path,
        {
            "name": {
                "type": "text",
                "criteria": criteria,
                "value": "alp",
                "format": Format().set_bold(),
            }
        },
    )
    ((_, rule),) = _rules(ws)
    assert rule.type == kind


# Excel omits a flag that is at its default, so `bottom` absent means top and
# `aboveAverage` absent means above. The expectations below are the attribute
# values as written, which is what makes each case tell the others apart.
@pytest.mark.parametrize(
    "criteria,bottom,percent",
    [
        ("top", None, None),
        ("bottom", True, None),
        ("top_percent", None, True),
        ("bottom_percent", True, True),
    ],
)
def test_every_top_criteria(tmp_path, criteria, bottom, percent):
    ws = _sheet(
        tmp_path,
        {"score": {"type": "top", "criteria": criteria, "value": 1, "format": Format().set_bold()}},
    )
    ((_, rule),) = _rules(ws)
    assert rule.type == "top10"
    assert rule.rank == 1
    assert (rule.bottom, rule.percent) == (bottom, percent)


@pytest.mark.parametrize(
    "criteria,above,equal",
    [
        ("above", None, None),
        ("below", False, None),
        ("equal_or_above", None, True),
        ("equal_or_below", False, True),
    ],
)
def test_every_average_criteria(tmp_path, criteria, above, equal):
    """Excel models all four as aboveAverage with two flags, not four types."""
    ws = _sheet(
        tmp_path,
        {"score": {"type": "average", "criteria": criteria, "format": Format().set_bold()}},
    )
    ((_, rule),) = _rules(ws)
    assert rule.type == "aboveAverage"
    assert (rule.aboveAverage, rule.equalAverage) == (above, equal)


# --- validation -------------------------------------------------------------


def test_unknown_key_raises(tmp_path):
    """Every other option rejects these; this one used to drop them silently."""
    with pytest.raises(ValueError, match="conditional_formats: unknown key 'fromat'"):
        _sheet(
            tmp_path,
            {"score": {"type": "cell", "criteria": ">", "value": 1, "fromat": Format().set_bold()}},
        )


def test_unknown_key_names_the_accepted_ones(tmp_path):
    with pytest.raises(ValueError, match="bar_only"):
        _sheet(tmp_path, {"score": {"type": "duplicate", "nope": 1}})


@pytest.mark.parametrize(
    "rule, key",
    [
        ({"type": "2_color_scale", "min": 0, "max": 100}, "min"),
        ({"type": "data_bar", "format": Format().set_bold()}, "format"),
        ({"type": "3_color_scale", "format": Format().set_bold()}, "format"),
        ({"type": "icon_set", "icons": "3_arrows", "format": Format()}, "format"),
        ({"type": "duplicate", "color": "red"}, "color"),
    ],
)
def test_a_key_the_rule_type_does_not_use_raises(tmp_path, rule, key):
    """Each used to be accepted and silently ignored."""
    with pytest.raises(ValueError, match=f"rule does not use '{key}'"):
        _sheet(tmp_path, {"score": rule})


def test_threshold_type_without_thresholds_raises(tmp_path):
    with pytest.raises(ValueError, match="threshold_type"):
        _sheet(
            tmp_path,
            {"score": {"type": "icon_set", "icons": "3_arrows", "threshold_type": "number"}},
        )


@pytest.mark.parametrize(
    "rule",
    [
        {"type": "cell", "criteria": ">", "value": float("inf")},
        {"type": "cell", "criteria": "between", "min": float("nan"), "max": 1},
        {
            "type": "icon_set",
            "icons": "3_arrows",
            "thresholds": [1, float("inf")],
            "threshold_type": "number",
        },
    ],
)
def test_non_finite_value_raises(tmp_path, rule):
    """It would be written into the rule's formula as 'inf' or 'NaN'."""
    with pytest.raises(ValueError, match="finite"):
        _sheet(tmp_path, {"score": rule})


def test_wrong_value_type_names_the_key_and_column(tmp_path):
    with pytest.raises(ValueError, match=r"'value' has the wrong type.*column 'score'"):
        _sheet(tmp_path, {"score": {"type": "cell", "criteria": ">", "value": "ten"}})


@pytest.mark.parametrize(
    "rule, match",
    [
        ({"type": "cell", "criteria": ">", "value": 1, "min": 5}, "'min' is not used"),
        (
            {"type": "cell", "criteria": "between", "min": 1, "max": 5, "value": 3},
            "'value' is not used",
        ),
        ({"type": "cell", "criteria": ">", "value": True}, "has the wrong type: expected a number"),
        ({"type": "top", "value": True}, "has the wrong type: expected a number"),
    ],
)
def test_a_key_the_criteria_ignores_or_a_bool_number_raises(tmp_path, rule, match):
    """These were dropped, or taken as 1, without a word."""
    with pytest.raises(ValueError, match=match):
        _sheet(tmp_path, {"score": rule})


def test_a_rule_value_the_crate_refuses_is_a_value_error(tmp_path):
    with pytest.raises(ValueError, match="score"):
        _sheet(tmp_path, {"score": {"type": "top", "value": 0}})


# ---------------------------------------------------------------------------
# The conditional format types added after the first nine: icon sets, blank
# and error rules, formula and date rules, and the data bar's styling.
#
# Rules still apply to a column's data rows only, so each test reads back the
# range and the rule openpyxl parses. A data bar's newer settings live in an
# Excel 2010 extension openpyxl drops, so those are read from the sheet XML.
# ---------------------------------------------------------------------------


MORE_ROWS = [{"score": 10, "name": "alpha"}, {"score": -20, "name": ""}, {"score": 70, "name": "c"}]


def _write(formats, rows=MORE_ROWS):
    buf = io.BytesIO()
    write_worksheet(rows, buf, conditional_formats=formats)
    buf.seek(0)
    return buf


def _more_rules(buf):
    ws = openpyxl.load_workbook(buf).active
    return [(str(rng.sqref), rule) for rng in ws.conditional_formatting for rule in rng.rules]


def _xml(buf):
    buf.seek(0)
    return zipfile.ZipFile(buf).read("xl/worksheets/sheet1.xml").decode()


# --- icon sets --------------------------------------------------------------


def test_icon_set_defaults():
    ((rng, rule),) = _more_rules(_write({"score": {"type": "icon_set", "icons": "3_arrows"}}))
    assert rng == "A2:A4"
    assert rule.type == "iconSet"
    assert rule.iconSet.iconSet == "3Arrows"
    assert [v.type for v in rule.iconSet.cfvo] == ["percent"] * 3
    assert [v.val for v in rule.iconSet.cfvo] == [0, 33, 67]


@pytest.mark.parametrize("name", ["3_flags", "3 Flags", "three_flags", "3Flags"])
def test_icon_names_are_forgiving(name):
    ((_, rule),) = _more_rules(_write({"score": {"type": "icon_set", "icons": name}}))
    assert rule.iconSet.iconSet == "3Flags"


def test_traffic_lights_are_excels_default_and_written_as_such():
    """The file format leaves the default set unnamed."""
    ((_, rule),) = _more_rules(_write({"score": {"type": "icon_set", "icons": "3_traffic_lights"}}))
    assert rule.iconSet.iconSet is None


def test_icon_set_thresholds_reverse_and_icons_only():
    ((_, rule),) = _more_rules(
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
    ((_, rule),) = _more_rules(
        _write({"score": {"type": "icon_set", "icons": "5_arrows", "thresholds": [20, 40, 60, 80]}})
    )
    assert [v.val for v in rule.iconSet.cfvo] == [0, 20, 40, 60, 80]


def test_the_wrong_number_of_thresholds_is_refused():
    with pytest.raises(ValueError, match="3_arrows has 3 icons, so it takes 2 thresholds, not 3"):
        _write({"score": {"type": "icon_set", "icons": "3_arrows", "thresholds": [1, 2, 3]}})


def test_a_bool_threshold_is_refused():
    with pytest.raises(
        ValueError, match="'thresholds' has the wrong type: expected a number, not True"
    ):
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
    ((rng, rule),) = _more_rules(_write({"name": {"type": kind, "format": fmt}}))
    assert rng == "B2:B4"
    assert rule.type == excel
    assert rule.dxfId is not None


def test_formula_rule():
    fmt = Format().set_bold()
    ((rng, rule),) = _more_rules(
        _write({"name": {"type": "formula", "value": "=$A2<0", "format": fmt}})
    )
    assert rng == "B2:B4"
    assert rule.type == "expression"
    assert rule.formula == ["$A2<0"]


def test_a_formula_rule_needs_a_formula():
    with pytest.raises(ValueError, match="'formula' rule needs 'value'"):
        _write({"name": {"type": "formula"}})


def test_date_rule():
    rows = [{"when": "2026-12-01"}]
    ((_, rule),) = _more_rules(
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
