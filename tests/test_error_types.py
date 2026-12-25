"""The exception class says what kind of problem it was.

A filesystem refusal and Excel refusing the data need different handling.
Saving used to raise ``OSError`` for both, while the same kinds of failure
caught at write time raised ``RuntimeError``.
"""

import io
import os

import pytest
from test_notes_images import _png

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

ROWS = [{"a": 1}]
PNG = _png()


@pytest.mark.parametrize(
    "configure, match",
    [
        pytest.param(
            lambda f: f.sheet("S", ROWS).sheet("S", ROWS),
            "already been used",
            id="sheet_name_reused",
        ),
    ],
)
def test_excel_refusing_the_data_is_a_runtime_error(tmp_path, configure, match):
    with pytest.raises(RuntimeError, match=match):
        configure(FastExcel(str(tmp_path / "out.xlsx"))).save()


@pytest.mark.parametrize(
    "kwargs",
    [
        pytest.param({"defined_names": {"Nope!y": "=1"}}, id="defined_name_unknown_sheet"),
        pytest.param({"images": [{"row": 0, "col": 0, "data": b"not an image"}]}, id="image_type"),
        pytest.param(
            {"images": [{"row": 0, "col": 0, "data": PNG, "url": "not a link"}]}, id="image_url"
        ),
    ],
)
def test_a_bad_option_value_is_a_value_error(tmp_path, kwargs):
    """These used to raise RuntimeError, as if Excel had refused the data."""
    with pytest.raises(ValueError):
        write_worksheet(ROWS, str(tmp_path / "out.xlsx"), **kwargs)


@pytest.mark.parametrize(
    "kwargs, match",
    [
        ({"merge_ranges": [(-1, 0, 0, 1, "x")]}, "'first_row' is out of range"),
        ({"merge_ranges": [(0, 0, 0, 70000, "x")]}, "past Excel's last column"),
        ({"merge_ranges": [(0, 0, 0, 20000, "x")]}, "past Excel's last column"),
        ({"merge_ranges": [(0, 0, 0, 0, "x")]}, "single cell"),
        ({"merge_ranges": [(0, 0, 1, 1, "x"), (1, 1, 1, 2, "y")]}, "overlaps"),
        ({"sheet_view": {"zoom": 70000}}, "'zoom' must be 10 to 400"),
        ({"sheet_view": {"zoom": "x"}}, "'zoom' has the wrong type"),
        ({"sheet_view": {"tab_color": 5}}, "'tab_color' has the wrong type"),
        ({"page_setup": {"paper_size": 300}}, "'paper_size' is out of range"),
        ({"page_setup": {"first_page_number": -1}}, "'first_page_number' is out of range"),
        ({"page_setup": {"margins": {"left": "a"}}}, "'margins.left' has the wrong type"),
        ({"outline": {"rows": [{"from": -1, "to": 2}]}}, "'from' is out of range"),
        ({"outline": {"rows": [{"from": 3, "to": 4}] * 8}}, "more than 7 deep"),
        ({"cells": {"C1": {"format": "bold"}}}, "'format' has the wrong type"),
        ({"header_row": 1_048_574, "totals_row": {"a": "sum"}}, "totals row would go on row"),
    ],
)
def test_a_bad_layout_option_is_a_value_error(tmp_path, kwargs, match):
    """These raised OverflowError, TypeError or RuntimeError, naming no key."""
    kwargs.setdefault("header_row", 3)
    with pytest.raises(ValueError, match=match):
        write_worksheet(ROWS, str(tmp_path / "out.xlsx"), **kwargs)


@pytest.mark.parametrize(
    "data, where",
    [
        pytest.param([{"a": "x" * 40_000}], "record 0, key 'a'", id="records"),
        pytest.param("pandas", "column 'a'", id="arrow"),
    ],
)
def test_a_string_past_excels_limit_is_a_value_error_naming_the_cell(data, where):
    """It used to be a RuntimeError naming nothing."""
    if data == "pandas":
        data = pytest.importorskip("pandas").DataFrame({"a": ["x" * 40_000]})
    with pytest.raises(ValueError, match=rf"^{where}: a string of 40000 characters .*32,767"):
        write_worksheet(data, io.BytesIO())


def test_excel_errors_are_not_os_errors(tmp_path):
    """The class is what changed, not the message."""
    with pytest.raises(RuntimeError, match="sheet name 'S' has already been used") as caught:
        FastExcel(str(tmp_path / "dup.xlsx")).sheet("S", ROWS).sheet("S", ROWS).save()
    assert not isinstance(caught.value, OSError)


def test_the_filesystem_refusing_is_an_os_error(tmp_path):
    """A missing directory, so no permission setup is needed."""
    with pytest.raises(OSError):
        write_worksheet(ROWS, str(tmp_path / "no" / "such" / "dir" / "out.xlsx"))


def test_a_buffer_target_reports_the_same_way():
    """The target does not change what kind of problem a reused name is."""
    with pytest.raises(RuntimeError, match="already been used"):
        FastExcel(io.BytesIO()).sheet("S", ROWS).sheet("S", ROWS).save()


def _csv(target):
    from rustpy_xlsxwriter import write_csv

    write_csv(ROWS, target)


def _xlsx(target):
    write_worksheet(ROWS, target)


@pytest.mark.parametrize("write", [_csv, _xlsx])
def test_a_missing_directory_is_file_not_found(tmp_path, write):
    with pytest.raises(FileNotFoundError):
        write(str(tmp_path / "missing" / ("out.csv" if write is _csv else "out.xlsx")))


@pytest.mark.skipif(hasattr(os, "geteuid") and os.geteuid() == 0, reason="root writes anyway")
@pytest.mark.parametrize("write", [_csv, _xlsx])
def test_a_read_only_target_is_a_permission_error(tmp_path, write):
    target = tmp_path / "out"
    target.write_text("old")
    target.chmod(0o444)
    try:
        with pytest.raises(PermissionError):
            write(str(target))
    finally:
        target.chmod(0o644)


def _not_a_frame():
    pd = pytest.importorskip("pandas")
    pl = pytest.importorskip("polars")
    return [
        (pd.Series([1]), r"pandas Series.*\.to_frame\(\)"),
        (pl.Series("a", [1]), r"polars Series.*\.to_frame\(\)"),
        (pl.DataFrame({"a": [1]}).lazy(), r"polars LazyFrame.*\.collect\(\)"),
    ]


@pytest.mark.parametrize("index", range(3))
def test_a_series_or_lazyframe_is_a_type_error(index):
    from rustpy_xlsxwriter import write_csv, write_worksheets

    data, match = _not_a_frame()[index]
    with pytest.raises(TypeError, match=match):
        write_worksheet(data, io.BytesIO())
    with pytest.raises(TypeError, match=match):
        write_worksheets([("S", data)], io.BytesIO())
    with pytest.raises(TypeError, match=match):
        write_csv(data, io.BytesIO())


def test_a_reused_sheet_name_is_shown_as_written():
    """The crate lowercases the name it reports; the caller never wrote that."""
    with pytest.raises(RuntimeError, match="sheet name 'Sales' has already been used$"):
        FastExcel(io.BytesIO()).sheet("Sales", ROWS).sheet("Sales", ROWS).save()


def test_a_name_reused_in_another_case_names_both():
    with pytest.raises(
        RuntimeError, match="'sales' has already been used \\(as 'Sales'; .*ignoring case"
    ):
        FastExcel(io.BytesIO()).sheet("Sales", ROWS).sheet("sales", ROWS).save()


def test_a_chartsheet_reusing_a_data_sheet_name_is_shown_as_written():
    from rustpy_xlsxwriter import write_worksheets

    with pytest.raises(RuntimeError, match="'SALES' has already been used \\(as 'Sales'"):
        write_worksheets(
            [("Sales", ROWS)],
            io.BytesIO(),
            chartsheets={"SALES": {"source": "Sales", "type": "line", "series": ["a"]}},
        )


# A wrong type or a non-str key in an option is a ValueError naming it, not
# PyO3's bare TypeError.
@pytest.mark.parametrize(
    "kwargs, match",
    [
        ({"table": {"banded_rows": "yes"}}, "'banded_rows' has the wrong type"),
        ({"table": {"name": 5}}, "'name' has the wrong type"),
        ({"properties": {"title": 5}}, "'title' has the wrong type"),
        ({"protection": {"sort": "yes"}}, "'sort' has the wrong type"),
        ({"defined_names": {"x": 5}}, "defined_names: 'x' has the wrong type"),
        ({"page_setup": {1: "x"}}, "page_setup: keys must be strings"),
        ({"sheet_view": {1: "x"}}, "sheet_view: keys must be strings"),
        ({"outline": {1: "x"}}, "outline: keys must be strings"),
        ({"conditional_formats": {1: {}}}, "conditional_formats: keys must be strings"),
        ({"data_validations": {1: {}}}, "data_validations: keys must be strings"),
        ({"ignore_errors": {1: "x"}}, "ignore_errors: keys must be strings"),
        ({"ignore_errors": ["a", "a"]}, "'a' is listed twice"),
        ({"freeze_row": -1}, "'freeze_row' is out of range"),
        ({"freeze_col": -1}, "'freeze_col' is out of range"),
    ],
)
def test_bad_option_values_raise_value_error(kwargs, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet([{"a": 1}], io.BytesIO(), **kwargs)


def test_autofilter_over_table_with_buttons_off_says_to_drop_autofilter():
    with pytest.raises(ValueError, match="drop autofilter$"):
        write_worksheet([{"a": 1}], io.BytesIO(), table={"autofilter": False}, autofilter=True)


@pytest.mark.parametrize(
    "kwargs, match",
    [
        ({"notes": {1: "x"}}, "notes: keys must be strings"),
        ({"notes": {"a": {"text": "x", "visible": "y"}}}, r"notes\['a'\]: 'visible'"),
        ({"note_columns": {1: "a"}}, "note_columns: keys must be strings"),
        ({"sparklines": {1: {"from": "a", "to": "b"}}}, "sparklines: keys must be strings"),
        (
            {"sparklines": {"a": {"from": "a", "to": "b", "markers": "y"}}},
            r"sparklines\['a'\]: 'markers'",
        ),
        ({"charts": [{"type": "line", "series": ["a"], "title": 5}]}, r"charts\[0\]: 'title'"),
        ({"textboxes": [{"text": 5}]}, r"textboxes\[0\]: 'text'"),
        (
            {"images": [{"data": PNG, "row": 1, "col": 0, "alt_text": 5}]},
            r"images\[0\]: 'alt_text'",
        ),
        ({"images": {"path": "p.png"}}, "images must be a list"),
        ({"table": {"name": 5}}, "table: 'name'"),
        ({"header_row": -1}, "'header_row' is out of range"),
        ({"freeze_row": 2_000_000}, "past Excel's last row"),
        (
            {"conditional_formats": {"a": {"type": "formula", "value": "=SUM(A1"}}},
            "conditional_formats: the formula looks malformed",
        ),
        (
            {
                "conditional_formats": {
                    "a": {"type": "icon_set", "icons": "3_arrows", "thresholds": 5}
                }
            },
            "conditional_formats: 'thresholds'",
        ),
        (
            {"data_validations": {"a": {"type": "custom", "formula": "=LEN(A2"}}},
            "data_validations: the formula looks malformed",
        ),
    ],
)
def test_round8_bad_options_raise_value_error(kwargs, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet([{"a": 1, "b": 2}], io.BytesIO(), **kwargs)


def test_round8_sheet_keyed_options_raise_value_error():
    import io

    with pytest.raises(ValueError, match="header_row"):
        write_worksheets([("S", [{"a": 1}])], io.BytesIO(), header_row={"S": -1})
    with pytest.raises(ValueError, match="chartsheets"):
        write_worksheets([("S", [{"a": 1}])], io.BytesIO(), chartsheets={1: {}})
    with pytest.raises(TypeError, match="must be a dict"):
        FastExcel(io.BytesIO()).chartsheet("C", "S", None)


def test_an_aware_property_past_the_calendar_raises_value_error():
    import datetime as dt
    import io

    tz = dt.timezone(dt.timedelta(hours=5))
    with pytest.raises(ValueError, match="outside the dates"):
        write_worksheet(
            [{"a": 1}], io.BytesIO(), properties={"custom": {"x": dt.datetime(1, 1, 1, tzinfo=tz)}}
        )


@pytest.mark.parametrize(
    "kwargs, match",
    [
        ({"charts": [{"type": "line", "series": {"values": "a"}}]}, "'series' must be a list"),
        ({"charts": [{"type": "line", "series": ["a"], "style": 300}]}, "'style' must be 1 to 48"),
        ({"images": [{"path": b"x.png"}]}, "'path' must be a str or os.PathLike"),
        ({"table": {"name": "A1"}}, "table: 'name' \"A1\" is invalid"),
        ({"table": {"name": ""}}, "table: 'name' is empty"),
        ({"conditional_formats": {"a": {"type": "top", "value": 0}}}, "value must be 1 to 1000"),
    ],
)
def test_round9_bad_options_raise_value_error(kwargs, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet([{"a": 1}], io.BytesIO(), **kwargs)


def test_round9_options_still_accepted():
    import numpy as np

    write_worksheet([{"a": 1}], io.BytesIO(), images={}, charts={}, textboxes={}, buttons={})
    write_worksheet([{"a": 1}], io.BytesIO(), textboxes=[{"text": "x", "border": np.bool_(False)}])
    write_worksheet([], io.BytesIO(), conditional_formats={"a": {"type": "top", "value": 5}})


def test_a_second_save_to_a_buffer_is_refused():
    buf = io.BytesIO()
    excel = FastExcel(buf, output_format="csv").sheet("A", [{"a": 1}])
    excel.save()
    with pytest.raises(RuntimeError, match="append a second copy"):
        excel.save()
    assert buf.getvalue() == b"a\n1\n"


@pytest.mark.parametrize(
    "formula",
    ["=[@[Item '#]]*2", "=SUM(Table1[[#This Row],[Item '#]])", '=COUNTA([Screen 15"])'],
)
def test_structured_references_pass_the_formula_check(formula):
    write_worksheet(
        [{"Item #": 1, 'Screen 15"': 2}], io.BytesIO(), table=True, formula_columns={"c": formula}
    )


def test_an_unknown_top_criteria_is_named_before_the_value():
    with pytest.raises(ValueError, match="unknown criteria 'middle'"):
        write_worksheet(
            [{"a": 1}],
            io.BytesIO(),
            conditional_formats={"a": {"type": "top", "criteria": "middle", "value": 5000}},
        )


def test_a_polars_datetime_past_chrono_raises_value_error():
    import polars as pl

    d = (
        pl.Series("d", [2**62])
        .cast(pl.Datetime("ms"))
        .dt.replace_time_zone("UTC")
        .dt.convert_time_zone("Asia/Jakarta")
    )
    with pytest.raises(ValueError, match="column 'd'"):
        write_worksheet(pl.DataFrame([d]), io.BytesIO())


@pytest.mark.parametrize(
    "kwargs, match",
    [
        ({"compression_level": 2**70}, "compression_level must be between 1 and 9"),
        (
            {
                "conditional_formats": {
                    "a": {"type": "text", "criteria": "contains", "value": "z" * 300}
                }
            },
            "past the 255 Excel allows",
        ),
        ({"sheet_view": {"tab_color": "nope"}}, "sheet_view: 'tab_color'"),
        ({"totals_row": {"a": "sum"}, "totals_label": "Total"}, "totals_label would overwrite"),
    ],
)
def test_round10_bad_options_raise_value_error(kwargs, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet([{"a": 1, "b": 2}], io.BytesIO(), **kwargs)


def test_an_image_error_names_the_image_and_path():
    with pytest.raises(FileNotFoundError, match=r"images\[0\].*nope"):
        write_worksheet([{"a": 1}], io.BytesIO(), images=[{"path": "/nope/logo.png"}])


def test_an_automatic_table_name_clash_says_so():
    with pytest.raises(ValueError, match="automatic name"):
        write_worksheets(
            [("S1", [{"a": 1}]), ("S2", [{"a": 1}])],
            io.BytesIO(),
            table={"S1": {"name": "Table2"}, "S2": True},
        )


def test_a_short_write_to_a_raw_file_raises():
    from rustpy_xlsxwriter import write_csv

    r, w = os.pipe()
    try:
        os.set_blocking(w, False)
        with io.FileIO(w, "wb", closefd=False) as f, pytest.raises(BlockingIOError):
            write_csv([{"a": "x" * 100}] * 2000, f)
    finally:
        os.close(r)
        os.close(w)


def test_a_custom_writer_is_written_once_whatever_write_returns():
    from rustpy_xlsxwriter import write_csv

    class Writer:
        def __init__(self, ret):
            self.buf, self.ret = bytearray(), ret

        def write(self, data):
            self.buf += data
            return self.ret

    for ret in (True, 0, None, 3):
        w = Writer(ret)
        write_csv([{"a": i} for i in range(5)], w)
        assert bytes(w.buf) == b"a\n0\n1\n2\n3\n4\n"


def test_the_automatic_table_name_hint_ignores_case():
    with pytest.raises(ValueError, match="automatic name"):
        write_worksheets(
            [("S1", [{"a": 1}]), ("S2", [{"a": 1}])],
            io.BytesIO(),
            table={"S1": True, "S2": {"name": "table1"}},
        )
