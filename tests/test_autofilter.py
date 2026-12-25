"""Autofilter — filter dropdowns over the header row and its data.

The range depends on the final row count, which constant-memory mode only
knows once the last row is flushed, so it is applied after the data. These
tests pin the computed range for every data path and every row offset.
"""

import io
import warnings

import openpyxl
import pytest
from conftest import sheet_xml

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets


def _records(n=5):
    return [{"name": f"n{i}", "score": i * 1.5, "count": i} for i in range(n)]


def _ref(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb.active
    return ws.auto_filter.ref


def test_off_by_default(tmp_path):
    path = tmp_path / "off.xlsx"
    write_worksheet(_records(), str(path))
    assert _ref(path) is None


def test_covers_header_and_all_data_rows(tmp_path):
    path = tmp_path / "on.xlsx"
    write_worksheet(_records(5), str(path), autofilter=True)
    # 3 columns, header on row 1 plus 5 data rows.
    assert _ref(path) == "A1:C6"


def test_range_follows_header_row(tmp_path):
    path = tmp_path / "offset.xlsx"
    write_worksheet(
        _records(4),
        str(path),
        header_row=2,
        merge_ranges=[(0, 0, 0, 2, "Banner")],
        autofilter=True,
    )
    # Header on sheet row 3, 4 data rows below it.
    assert _ref(path) == "A3:C7"


def test_empty_records_filters_header_only(tmp_path):
    path = tmp_path / "empty.xlsx"
    write_worksheet([], str(path), autofilter=True)
    # No headers were written, so there is nothing to filter.
    assert _ref(path) is None


def test_single_row(tmp_path):
    path = tmp_path / "one.xlsx"
    write_worksheet(_records(1), str(path), autofilter=True)
    assert _ref(path) == "A1:C2"


def test_combines_with_freeze_and_banding(tmp_path):
    path = tmp_path / "combo.xlsx"
    write_worksheet(
        _records(4),
        str(path),
        freeze_row=1,
        banded_rows="#F2F2F2",
        autofilter=True,
    )
    ws = openpyxl.load_workbook(path).active
    assert ws.auto_filter.ref == "A1:C5"
    assert ws.freeze_panes == "A2"
    assert ws.cell(row=3, column=1).fill.fgColor.rgb == "FFF2F2F2"


@pytest.mark.parametrize("frame", ["pandas", "polars"])
def test_dataframe_paths(tmp_path, frame):
    mod = pytest.importorskip(frame)
    df = mod.DataFrame({"a": [1, 2, 3], "b": ["x", "y", "z"]})
    path = tmp_path / f"{frame}.xlsx"
    write_worksheet(df, str(path), autofilter=True)
    assert _ref(path) == "A1:B4"


def test_dataframe_fallback_path(tmp_path):
    """The non-Arrow writer reports its row count separately."""
    from tests.test_row_layout import _FakeFrame

    df = _FakeFrame({"a": [1, 2, 3, 4]}, kinds=["i"])
    path = tmp_path / "fallback.xlsx"
    write_worksheet(df, str(path), autofilter=True)
    assert _ref(path) == "A1:A5"


def test_multi_sheet_is_per_sheet(tmp_path):
    path = tmp_path / "multi.xlsx"
    write_worksheets(
        [("Filtered", _records(3)), ("Plain", _records(3))],
        str(path),
        autofilter={"Filtered": True},
    )
    assert _ref(path, "Filtered") == "A1:C4"
    assert _ref(path, "Plain") is None


def test_multi_sheet_general_key(tmp_path):
    path = tmp_path / "general.xlsx"
    write_worksheets(
        [("A", _records(2)), ("B", _records(3))],
        str(path),
        autofilter={"general": True},
    )
    assert _ref(path, "A") == "A1:C3"
    assert _ref(path, "B") == "A1:C4"


def test_fastexcel_builder(tmp_path):
    path = tmp_path / "builder.xlsx"
    FastExcel(str(path)).sheet("S", _records(6), autofilter=True).save()
    assert _ref(path, "S") == "A1:C7"


def test_condition_on_a_formula_column_raises(tmp_path):
    """Its cached result is blank until Excel recalculates, so every row hid."""
    with pytest.raises(ValueError, match="'c' is a formula column"):
        write_worksheet(
            [{"a": 1}, {"a": 5}],
            str(tmp_path / "f.xlsx"),
            formula_columns={"c": "=A{row}*2"},
            autofilter={"c": [2]},
        )


def test_plain_autofilter_over_a_formula_column_is_fine(tmp_path):
    path = tmp_path / "f.xlsx"
    write_worksheet(
        [{"a": 1}, {"a": 5}],
        str(path),
        formula_columns={"c": "=A{row}*2"},
        autofilter=True,
    )
    assert _ref(path) == "A1:B3"


def test_csv_warns_that_autofilter_is_dropped(tmp_path):
    path = tmp_path / "o.csv"
    with pytest.warns(UserWarning, match="autofilter"):
        FastExcel(str(path)).sheet("S", _records(2), autofilter=True).save()


# ---------------------------------------------------------------------------
# Autofilter criteria: ``autofilter`` as a dict of column name to condition.
#
# Excel does not apply a saved filter when it opens a file; it trusts the file
# to have hidden the rows that do not match. So each test checks both halves:
# the filter written into the sheet, and which rows came out hidden.
# ---------------------------------------------------------------------------


ROWS = [
    {"region": "North", "amount": 10, "note": "order"},
    {"region": "South", "amount": 20, "note": ""},
    {"region": "East", "amount": 30, "note": "reorder"},
    {"region": "north ", "amount": 40, "note": "border"},
]


def _write(autofilter, rows=ROWS, **kwargs):
    buf = io.BytesIO()
    write_worksheet(rows, buf, sheet_name="Data", autofilter=autofilter, **kwargs)
    buf.seek(0)
    return buf


def _hidden(buf, sheet="Data"):
    buf.seek(0)
    ws = openpyxl.load_workbook(buf)[sheet]
    return [r for r in range(2, ws.max_row + 1) if ws.row_dimensions[r].hidden]


def test_a_list_keeps_the_rows_holding_one_of_its_values():
    buf = _write({"region": ["North", "South"]})
    xml = sheet_xml(buf)
    assert '<autoFilter ref="A1:C5">' in xml
    assert '<filter val="North"/>' in xml and '<filter val="South"/>' in xml
    # Excel trims and ignores case, so "north " matches "North" and stays.
    assert _hidden(buf) == [4]


def test_none_in_a_list_keeps_blanks():
    buf = _write({"note": [None, "order"]})
    assert 'blank="1"' in sheet_xml(buf)
    assert _hidden(buf) == [4, 5]


def test_none_in_a_list_also_keeps_the_na_rep_text():
    """Missing cells hold na_rep, so matching blanks alone hid every row."""
    rows = [{"a": 1, "b": None}, {"a": 2, "b": "x"}, {"a": 3}]
    buf = _write({"b": [None]}, rows=rows, na_rep="-")
    assert _hidden(buf) == [3]


def test_numbers_in_a_list():
    assert _hidden(_write({"amount": [20, 40]})) == [2, 4]


def test_a_custom_condition():
    buf = _write({"amount": {"criteria": ">", "value": 15}})
    assert '<customFilter operator="greaterThan" val="15"/>' in sheet_xml(buf)
    assert _hidden(buf) == [2]


def test_two_conditions_joined_by_and():
    buf = _write({"amount": {"criteria": ">=", "value": 20, "and": {"criteria": "<", "value": 40}}})
    assert '<customFilters and="1">' in sheet_xml(buf)
    assert _hidden(buf) == [2, 5]


def test_two_conditions_joined_by_or():
    buf = _write({"amount": {"criteria": "<", "value": 15, "or": {"criteria": ">", "value": 35}}})
    assert "<customFilters>" in sheet_xml(buf)
    assert _hidden(buf) == [3, 4]


def test_text_criteria():
    buf = _write({"note": {"criteria": "contains", "value": "order"}})
    assert 'val="*order*"' in sheet_xml(buf)
    assert _hidden(buf) == [3]
    assert _hidden(_write({"note": {"criteria": "begins_with", "value": "re"}})) == [2, 3, 5]


def test_filters_on_two_columns_both_apply():
    buf = _write({"region": ["North", "East"], "amount": {"criteria": ">", "value": 15}})
    assert _hidden(buf) == [2, 3]


def test_true_still_means_buttons_only():
    buf = _write(True)
    assert "<autoFilter" in sheet_xml(buf)
    assert _hidden(buf) == []


def test_an_unknown_column_warns_and_keeps_the_buttons():
    with pytest.warns(UserWarning, match="ghost"):
        buf = _write({"ghost": ["x"]})
    assert "<autoFilter" in sheet_xml(buf)
    assert _hidden(buf) == []


@pytest.mark.parametrize(
    ("spec", "match"),
    [
        ({"amount": {"criteria": "~", "value": 1}}, "unknown criteria '~'"),
        ({"amount": {"criteria": ">"}}, "needs 'criteria' and 'value'"),
        ({"amount": []}, "an empty list"),
        ({"amount": [True]}, "only strings and numbers"),
        (
            {
                "amount": {
                    "criteria": ">",
                    "value": 1,
                    "and": {"criteria": "<", "value": 9},
                    "or": {"criteria": "<", "value": 9},
                }
            },
            "'and' or 'or', not both",
        ),
        (
            {
                "amount": {
                    "criteria": ">",
                    "value": 1,
                    "and": {"criteria": "<", "value": 9, "and": {"criteria": "<", "value": 5}},
                }
            },
            "at most two conditions",
        ),
        ({"amount": {"criteria": ">", "value": 1, "with": 2}}, "unknown key 'with'"),
        ({"amount": "big"}, "a list of values or a condition dict"),
    ],
)
def test_bad_filters_are_refused(spec, match):
    with pytest.raises(ValueError, match=match):
        _write(spec)


@pytest.mark.parametrize("kind", ["pandas", "polars", "generator"])
def test_every_input_kind(kind):
    if kind == "generator":
        data = (row for row in ROWS)
    else:
        data = pytest.importorskip(kind).DataFrame(ROWS)
    assert _hidden(_write({"amount": {"criteria": ">", "value": 15}}, rows=data)) == [2]


def test_nothing_is_printed(capfd):
    _write({"region": ["North"], "amount": {"criteria": ">", "value": 15}})
    assert capfd.readouterr().err == ""


def test_write_worksheets_per_sheet():
    buf = io.BytesIO()
    write_worksheets(
        [("A", ROWS), ("B", ROWS)],
        buf,
        autofilter={"A": {"region": ["East"]}, "B": True},
    )
    assert _hidden(buf, "A") == [2, 3, 5]
    assert _hidden(buf, "B") == []


def test_fast_excel():
    buf = io.BytesIO()
    FastExcel(buf).sheet("S", ROWS, autofilter={"region": ["South"]}).save()
    assert _hidden(buf, "S") == [2, 4, 5]


def test_a_table_with_filter_criteria_is_refused():
    with pytest.raises(ValueError, match="table.*autofilter"):
        _write({"region": ["North"]}, table=True)


def test_csv_output_warns_that_it_is_dropped():
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        FastExcel(io.BytesIO(), output_format="csv").sheet(
            "S", ROWS, autofilter={"region": ["North"]}
        ).save()
    assert any("autofilter" in str(w.message) for w in caught)


def test_numpy_numbers_filter_like_python_ones():
    import numpy as np

    assert _hidden(_write({"amount": list(np.array([20, 40]))})) == [2, 4]
    with pytest.raises(ValueError, match="only strings and numbers"):
        _write({"amount": [np.bool_(True)]})


def test_an_empty_dict_turns_the_filter_on_in_both_apis():
    buf = io.BytesIO()
    FastExcel(buf).sheet("Data", ROWS, autofilter={}).save()
    assert "<autoFilter" in sheet_xml(buf)
    assert "<autoFilter" in sheet_xml(_write({}))


def _dated(kind):
    from datetime import date, time

    if kind == "records":
        return [{"d": "x", "b": 1}, {"d": date(2024, 1, 3), "b": True}, {"d": time(1), "b": 2}]
    if kind == "fallback":
        from tests.test_row_layout import _FakeFrame

        return _FakeFrame({"d": [date(2024, 1, 2)], "b": [True]}, kinds=["M", "b"])
    mod = pytest.importorskip(kind)
    return mod.DataFrame({"d": [date(2024, 1, 2), date(2024, 1, 3)], "b": [True, False]})


@pytest.mark.parametrize("kind", ["records", "pandas", "polars", "fallback"])
@pytest.mark.parametrize(
    "spec",
    [
        {"d": {"criteria": ">", "value": 45293}},
        {"d": ["2024-01-02"]},
        {"b": ["TRUE"]},
        {"b": {"criteria": "!=", "value": "FALSE"}},
    ],
)
def test_a_condition_on_a_date_or_bool_column_is_refused(kind, spec):
    """The crate hides at save every row whose cell is a date or a bool."""
    with pytest.raises(ValueError, match="dates, times or booleans"):
        _write(spec, rows=_dated(kind))


def _dated_with_blank(kind):
    from datetime import date

    # Not last: openpyxl does not see an empty last row.
    cols = {"d": [date(2024, 1, 2), None, date(2024, 1, 3)], "b": [True, None, False]}
    if kind == "records":
        return [dict(zip(cols, row, strict=True)) for row in zip(*cols.values(), strict=True)]
    return pytest.importorskip(kind).DataFrame(cols)


@pytest.mark.parametrize("kind", ["records", "pandas", "polars"])
@pytest.mark.parametrize(
    ("spec", "hidden"),
    [
        ({"d": [None]}, [2, 4]),
        ({"d": [float("nan")]}, [2, 4]),
        ({"b": [None]}, [2, 4]),
        ({"d": {"criteria": "!=", "value": " "}}, [3]),
        ({"b": {"criteria": "not_equal_to", "value": " "}}, [3]),
    ],
)
def test_blanks_or_non_blanks_on_a_date_or_bool_column_are_allowed(kind, spec, hidden):
    """The crate matches blanks and non-blanks against date and bool cells."""
    assert _hidden(_write(spec, rows=_dated_with_blank(kind))) == hidden


def test_a_text_list_on_a_mixed_text_and_date_column_names_the_real_problem():
    with pytest.raises(ValueError, match="cannot match date/bool cells"):
        _write({"d": ["x"]}, rows=_dated("records"))


def test_non_blanks_joined_with_another_condition_is_still_refused():
    spec = {"d": {"criteria": "!=", "value": " ", "and": {"criteria": "<", "value": 5}}}
    with pytest.raises(ValueError, match="cannot match date/bool cells"):
        _write(spec, rows=_dated("records"))


def test_nan_in_a_list_means_missing():
    """A NaN cell is written as na_rep, so NaN picks blanks and that text."""
    import numpy as np

    rows = [{"n": 1.0}, {"n": float("nan")}, {"n": 3.0}]
    assert _hidden(_write({"n": [np.nan]}, rows=rows)) == [2, 4]
    assert _hidden(_write({"n": [float("nan"), 3.0]}, rows=rows, na_rep="-")) == [2]


@pytest.mark.parametrize("value", [float("nan"), float("inf"), float("-inf")])
def test_a_non_finite_condition_value_is_refused(value):
    with pytest.raises(ValueError, match="use a finite number"):
        _write({"amount": {"criteria": "<", "value": value}})


def test_an_int_past_2_53_is_matched_as_the_text_it_is_written_as():
    import numpy as np

    big = 2**53 + 1
    rows = [{"n": big}, {"n": 2}, {"n": 2**70}]
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        assert _hidden(_write({"n": [big]}, rows=rows)) == [3, 4]
        assert _hidden(_write({"n": [np.uint64(big), 2**70]}, rows=rows)) == [3]
        assert _hidden(_write({"n": [2]}, rows=rows)) == [2, 4]


def _numbers(kind):
    cols = {"n": [1.0, float("nan"), 3.0], "t": ["a", None, "c"]}
    if kind == "records":
        return [dict(zip(cols, row, strict=True)) for row in zip(*cols.values(), strict=True)]
    if kind == "fallback":
        from tests.test_row_layout import _FakeFrame

        return _FakeFrame(cols, kinds=["f", "O"])
    return pytest.importorskip(kind).DataFrame(cols)


@pytest.mark.parametrize("kind", ["records", "pandas", "polars", "fallback"])
@pytest.mark.parametrize(
    "spec",
    [
        {"criteria": "!=", "value": " "},
        {"criteria": "!=", "value": "x"},
        {"criteria": ">", "value": 0, "and": {"criteria": "does_not_contain", "value": "x"}},
        {"criteria": "==", "value": "1"},
        ["1", 3],
    ],
)
def test_a_text_condition_on_a_number_column_is_refused(kind, spec):
    """The crate never matches a number cell against text, so it would hide
    every number row, non-blanks included."""
    with pytest.raises(ValueError, match="'n' holds numbers"):
        _write({"n": spec}, rows=_numbers(kind))


@pytest.mark.parametrize("kind", ["records", "pandas", "polars", "fallback"])
@pytest.mark.parametrize(
    ("spec", "hidden"),
    [
        ({"n": [1, 3]}, [3]),
        ({"n": [None]}, [2, 4]),
        ({"n": ["x"]}, [2, 3, 4]),
        ({"n": {"criteria": "==", "value": "x"}}, [2, 3, 4]),
        ({"t": {"criteria": "!=", "value": " "}}, [3]),
    ],
)
def test_numbers_and_text_that_cannot_equal_a_number_still_filter(kind, spec, hidden):
    assert _hidden(_write(spec, rows=_numbers(kind))) == hidden


def test_a_date_column_with_numbers_does_not_suggest_non_blanks():
    from datetime import date

    rows = [{"d": date(2024, 1, 2)}, {"d": 5}]
    with pytest.raises(ValueError, match="dates, times or booleans") as err:
        _write({"d": {"criteria": ">", "value": 1}}, rows=rows)
    assert "non-blanks" not in str(err.value)
    with pytest.raises(ValueError, match="'d' holds numbers"):
        _write({"d": {"criteria": "!=", "value": " "}}, rows=rows)


def test_an_infinity_in_a_list_matches_the_inf_value_text():
    inf = float("inf")
    rows = [{"n": 1.0}, {"n": inf}, {"n": -inf}, {"n": 2.0}]
    assert _hidden(_write({"n": [inf]}, rows=rows, inf_value="INF")) == [2, 4, 5]
    assert _hidden(_write({"n": [-inf, 1.0]}, rows=rows, inf_value="INF")) == [3, 5]
    with pytest.raises(ValueError, match="without inf_value an infinity is written as a blank"):
        _write({"n": [inf]}, rows=rows)


def test_an_infinity_condition_matches_the_inf_value_text():
    inf = float("inf")
    rows = [{"n": inf}, {"n": "x"}, {"n": -inf}]
    spec = {"n": {"criteria": "==", "value": inf}}
    assert _hidden(_write(spec, rows=rows, inf_value="INF")) == [3, 4]
    spec = {"n": {"criteria": "==", "value": -inf}}
    assert _hidden(_write(spec, rows=rows, inf_value="INF")) == [2, 3]


def test_a_blank_inf_value_makes_an_infinity_pick_blanks():
    """A blank inf_value is written as no cell, so matching "" hid every row."""
    import pandas as pd

    inf = float("inf")
    rows = [{"n": inf}, {"n": 1.0}, {"n": 2.0}]
    for data in (rows, pd.DataFrame(rows)):
        assert _hidden(_write({"n": [inf]}, rows=data, inf_value="")) == [3, 4]
        with pytest.raises(ValueError, match="inf_value is blank"):
            _write({"n": {"criteria": "==", "value": inf}}, rows=data, inf_value="")


@pytest.mark.parametrize(
    "spec, kwargs",
    [
        ({"n": [None]}, {"na_rep": "0"}),
        ({"n": [float("inf")]}, {"inf_value": "0"}),
        ({"n": {"criteria": "==", "value": float("inf")}}, {"inf_value": "0"}),
    ],
)
def test_a_numeric_na_rep_or_inf_value_is_refused_like_an_explicit_one(spec, kwargs):
    """The substituted "0" cannot match the number 0, so its row was hidden."""
    rows = [{"n": 0.0}, {"n": float("nan")}, {"n": float("inf")}, {"n": 3.0}]
    with pytest.raises(ValueError, match="'n' holds numbers.*na_rep or inf_value"):
        _write(spec, rows=rows, **kwargs)


def test_an_inf_comparison_on_numbers_explains_the_inf_value_text():
    rows = [{"n": float("inf")}, {"n": 1.0}]
    with pytest.raises(ValueError, match="stands for the na_rep or inf_value text"):
        _write({"n": {"criteria": "<", "value": float("inf")}}, rows=rows, inf_value="INF")


@pytest.mark.parametrize(
    "criteria",
    [
        "begins_with",
        "does_not_begin_with",
        "ends_with",
        "does_not_end_with",
        "contains",
        "does_not_contain",
    ],
)
def test_a_text_criteria_with_a_number_value_is_refused_on_numbers(criteria):
    """The crate matches a number cell only by value, so `contains 5` would
    hide 15 and 35 too."""
    rows = [{"n": 15}, {"n": 22}, {"n": 35}]
    with pytest.raises(ValueError, match="'n' holds numbers"):
        _write({"n": {"criteria": criteria, "value": 5}}, rows=rows)
    _write({"n": {"criteria": criteria, "value": 5}}, rows=[{"n": "15"}])


BIG = [2**60, 2**60 + 1, 2**61]


def _big_ints(kind):
    if kind == "records":
        return [{"id": v} for v in BIG]
    if kind == "fallback":
        from tests.test_row_layout import _FakeFrame

        return _FakeFrame({"id": BIG}, kinds=["i"])
    if kind == "pandas":
        return pytest.importorskip("pandas").DataFrame({"id": BIG}, dtype="uint64")
    return pytest.importorskip("polars").DataFrame({"id": BIG})


@pytest.mark.parametrize("kind", ["records", "pandas", "polars", "fallback"])
@pytest.mark.parametrize(
    ("spec", "hidden"),
    [
        ({"criteria": "!=", "value": 2**60}, [2]),
        ({"criteria": "begins_with", "value": str(2**60 + 1)}, [2, 4]),
        ({"criteria": "!=", "value": " "}, []),
        ([str(2**60 + 1)], [2, 4]),
    ],
)
def test_ints_past_2_53_are_text_so_text_conditions_filter(kind, spec, hidden):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        assert _hidden(_write({"id": spec}, rows=_big_ints(kind))) == hidden


def _all_nan(kind):
    nan = float("nan")
    if kind == "records":
        return [{"x": nan}] * 3
    if kind == "fallback":
        from tests.test_row_layout import _FakeFrame

        return _FakeFrame({"x": [nan] * 3}, kinds=["f"])
    return pytest.importorskip(kind).DataFrame({"x": [nan] * 3})


@pytest.mark.parametrize("kind", ["records", "pandas", "polars", "fallback"])
def test_an_all_nan_column_holds_only_text(kind):
    spec = {"x": {"criteria": "!=", "value": "n/a"}}
    assert _hidden(_write(spec, rows=_all_nan(kind), na_rep="n/a")) == [2, 3, 4]


def test_an_empty_fallback_frame_refuses_like_arrow():
    from tests.test_row_layout import _FakeFrame

    pd = pytest.importorskip("pandas")
    spec = {"d": {"criteria": ">", "value": 3}}
    for frame in (
        _FakeFrame({"d": []}, kinds=["M"]),
        pd.DataFrame({"d": pd.Series([], dtype="datetime64[ns]")}),
    ):
        with pytest.raises(ValueError, match="dates, times or booleans"):
            _write(spec, rows=frame)


# Excel shows a blank cell under a negative condition; the rows hidden at
# write time never match one, so such a condition refuses a column with
# blanks instead of opening with those rows hidden.
NEGATIVE = [
    {"criteria": "!=", "value": "closed"},
    {"criteria": "does_not_contain", "value": "clo"},
    {"criteria": "does_not_begin_with", "value": "c"},
    {"criteria": "does_not_end_with", "value": "d"},
]


def _blank_sources():
    import pandas as pd
    import polars as pl

    yield [{"status": "open"}, {"status": None}, {"status": "closed"}]
    yield [{"status": "open", "n": 1}, {"n": 2}, {"status": "closed", "n": 3}]
    yield [{"status": "open"}, {"status": ""}, {"status": "closed"}]
    df = pd.DataFrame({"status": ["open", None, "closed"]})
    yield df
    yield df.astype(object)
    yield pl.DataFrame({"status": ["open", None, "closed"]})


@pytest.mark.parametrize("condition", NEGATIVE)
def test_negative_condition_refuses_a_column_with_blanks(condition):
    for data in _blank_sources():
        with pytest.raises(ValueError, match="has blank cells"):
            write_worksheet(data, io.BytesIO(), autofilter={"status": condition})


def test_negative_condition_on_number_column_with_nan_refused():
    pd = pytest.importorskip("pandas")
    df = pd.DataFrame({"n": [1.0, float("nan"), 3.0]})
    with pytest.raises(ValueError, match="has blank cells"):
        write_worksheet(df, io.BytesIO(), autofilter={"n": {"criteria": "!=", "value": 0}})


def test_negative_condition_allowed_without_blanks_or_with_na_rep():
    rows = [{"status": "open"}, {"status": None}, {"status": "closed"}]
    cond = {"status": {"criteria": "!=", "value": "closed"}}
    write_worksheet(rows[::2], io.BytesIO(), autofilter=cond)
    buf = io.BytesIO()
    write_worksheet(rows, buf, autofilter=cond, na_rep="n/a")
    ws = openpyxl.load_workbook(buf).active
    assert [ws.row_dimensions[r].hidden for r in (2, 3, 4)] == [False, False, True]


def test_blank_matching_follows_and_or():
    rows = [{"status": "open"}, {"status": None}]
    neg = {"criteria": "!=", "value": "x"}
    pos = {"criteria": "==", "value": "open"}
    # Excel hides the blank under "!= x and == open": no mismatch.
    write_worksheet(rows, io.BytesIO(), autofilter={"status": {**neg, "and": pos}})
    with pytest.raises(ValueError, match="has blank cells"):
        write_worksheet(rows, io.BytesIO(), autofilter={"status": {**pos, "or": neg}})
    # Non-blanks hides blanks in Excel too.
    write_worksheet(rows, io.BytesIO(), autofilter={"status": {"criteria": "!=", "value": " "}})


def test_criteria_must_be_a_string():
    with pytest.raises(ValueError, match="criteria for 'a' must be a string"):
        write_worksheet([{"a": 1}], io.BytesIO(), autofilter={"a": {"criteria": 1, "value": 2}})


@pytest.mark.parametrize("value", ["a*", "b?", "x~y", "", " a", "a "])
def test_a_wildcard_or_padded_condition_value_is_refused(value):
    import io

    with pytest.raises(ValueError, match="wildcards|space-padded"):
        write_worksheet(
            [{"a": "abc"}], io.BytesIO(), autofilter={"a": {"criteria": "==", "value": value}}
        )


def test_a_wildcard_under_greater_than_is_kept():
    buf = io.BytesIO()
    write_worksheet([{"a": "abc"}], buf, autofilter={"a": {"criteria": ">", "value": "a*"}})
    assert '<customFilter operator="greaterThan" val="a*"/>' in sheet_xml(buf)
