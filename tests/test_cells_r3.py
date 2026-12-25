"""Round 3 fixes: cells, records, column widths, atomic replace, option checks."""

import contextvars
import datetime as dt
import io
import os
import subprocess
import sys
import textwrap
import warnings

import numpy as np
import openpyxl
import pandas as pd
import polars as pl
import pytest

import rustpy_xlsxwriter as rx
from rustpy_xlsxwriter import Format, write_csv, write_worksheet, write_worksheets

DATES = [dt.date(2024, 1, 1), dt.date(2024, 1, 2)]
SOURCES = {
    "records": lambda: [{"d": d, "n": i} for i, d in enumerate(DATES)],
    "pandas": lambda: pd.DataFrame({"d": pd.to_datetime(DATES), "n": [0, 1]}),
    "polars": lambda: pl.DataFrame({"d": DATES, "n": [0, 1]}),
}


@pytest.mark.parametrize("source", SOURCES)
def test_a_cell_below_the_data_on_a_formatted_row_of_a_date_column_is_a_number(tmp_path, source):
    path = tmp_path / "o.xlsx"
    write_worksheet(
        SOURCES[source](), str(path), cells={"A9": 5}, row_formats={8: Format().set_italic()}
    )
    cell = openpyxl.load_workbook(path).active["A9"]
    assert (cell.value, cell.number_format, cell.font.i) == (5, "General", True)


def test_a_row_format_number_format_still_wins_over_general(tmp_path):
    path = tmp_path / "o.xlsx"
    rows = SOURCES["records"]()
    write_worksheet(
        rows, str(path), cells={"A9": 5}, row_formats={8: Format().set_num_format("0.00")}
    )
    assert openpyxl.load_workbook(path).active["A9"].number_format == "0.00"


class _Grows:
    def __init__(self, record, how):
        self.record, self.how = record, how

    def __str__(self):
        if self.how == "add":
            self.record["extra"] = 1
        else:
            del self.record["a"]
            self.record["swapped"] = 1
        return "x"


@pytest.mark.parametrize(
    "how, said", [("add", "changed size"), ("swap", "keys changed")], ids=["size", "keys"]
)
def test_a_record_that_changes_while_written_is_a_runtime_error(how, said):
    record = {"a": 1}
    record["b"] = _Grows(record, how)
    with pytest.raises(RuntimeError, match=f"^record 0: the dict {said} while it was written$"):
        write_worksheet([record], io.BytesIO())


def test_numpy_float32_in_cells_and_merges_keeps_its_short_value(tmp_path):
    path = tmp_path / "o.xlsx"
    write_worksheet(
        [{"a": 1}],
        str(path),
        header_row=1,
        cells={"C1": np.float32(0.1)},
        merge_ranges=[(0, 0, 0, 1, np.float16(0.1))],
    )
    ws = openpyxl.load_workbook(path).active
    assert (ws["C1"].value, ws["A1"].value) == (0.1, 0.1)


def test_a_bad_value_in_write_worksheets_names_the_sheet():
    sheets = [("S1", [{"a": 1}]), ("S2", [{"a": 1, "b": 1j}])]
    with pytest.raises(ValueError, match=r"^sheet 'S2', record 0, key 'b': 1j is a complex"):
        write_worksheets(sheets, io.BytesIO())
    frame = pd.DataFrame({"b": pd.Series([1j], dtype=object)})
    with pytest.raises(ValueError, match=r"^sheet 'S2', column 'b': "):
        write_worksheets([("S1", [{"a": 1}]), ("S2", frame)], io.BytesIO())
    with pytest.raises(ValueError, match=r"^record 0, key 'b': "):
        write_worksheet([{"a": 1, "b": 1j}], io.BytesIO())


@pytest.mark.parametrize(
    "spec", [{"a": True}, [np.True_], {"a": "wide"}], ids=["bool", "np", "str"]
)
def test_column_widths_refuse_a_non_number_as_value_error(spec):
    with pytest.raises(
        ValueError, match=r"column_widths\[.*\] has the wrong type: expected a number"
    ):
        write_worksheet([{"a": 1}], io.BytesIO(), column_widths=spec)


def test_an_invalid_column_width_warning_names_the_sheet():
    with pytest.warns(UserWarning, match="^column_width on sheet 'S': invalid width -3"):
        write_worksheet([{"a": 1}], io.BytesIO(), sheet_name="S", column_width=-3)


FAR = np.datetime64(20000 - 1970, "Y").astype("datetime64[D]")


def test_an_out_of_range_date_reads_the_same_on_every_xlsx_path():
    calendar = r"20000-01-01 is outside Excel's calendar \(1900-01-01 to 9999-12-31\)"
    with pytest.raises(ValueError, match=r"^record 0, key 'a': " + calendar):
        write_worksheet([{"a": FAR}], io.BytesIO())
    with pytest.raises(ValueError, match=r"^cells: 'C1': " + calendar):
        write_worksheet([{"a": 1}], io.BytesIO(), cells={"C1": FAR})
    with pytest.raises(ValueError, match=r"^cells: 'C1': 0001-01-01 is outside Excel's calendar"):
        write_worksheet([{"a": 1}], io.BytesIO(), cells={"C1": dt.date(1, 1, 1)})
    with pytest.raises(
        ValueError, match=r"^record 0, key 'a': 20000-01-01 is outside the years 1 to 9999"
    ):
        write_csv([{"a": FAR}], io.BytesIO())


def _late_failing_csv_write(link):
    big = [{"a": i} for i in range(50_000)]
    with pytest.raises(ValueError, match="no column 'UNKNOWN'"):
        write_csv(big + [{"a": 1, "UNKNOWN": 2}], str(link))


@pytest.mark.skipif(os.name != "posix", reason="needs POSIX symlinks")
def test_a_failed_csv_write_through_a_symlink_keeps_the_old_content(tmp_path):
    real, link = tmp_path / "real.csv", tmp_path / "link.csv"
    real.write_text("old\n")
    link.symlink_to(real)
    _late_failing_csv_write(link)
    assert link.is_symlink() and real.read_text() == "old\n"
    assert sorted(p.name for p in tmp_path.iterdir()) == ["link.csv", "real.csv"]


@pytest.mark.skipif(os.name != "posix", reason="needs POSIX resource limits")
def test_a_failed_xlsx_write_through_a_symlink_keeps_the_old_content(tmp_path):
    real, link = tmp_path / "real.xlsx", tmp_path / "link.xlsx"
    write_worksheet([{"keep": "previous"}], str(real))
    old = real.read_bytes()
    link.symlink_to(real)
    script = textwrap.dedent(
        f"""
        import os, resource, signal
        from rustpy_xlsxwriter import write_worksheet
        signal.signal(signal.SIGXFSZ, signal.SIG_IGN)
        resource.setrlimit(resource.RLIMIT_FSIZE, (64 * 1024, resource.RLIM_INFINITY))
        rows = [{{"s": os.urandom(32).hex()}} for _ in range(20_000)]
        try:
            write_worksheet(rows, {str(link)!r}, dedupe_strings=True)
        except OSError as e:
            print("OSError", e)
        """
    )
    env = {**os.environ, "LLVM_PROFILE_FILE": os.devnull}
    done = subprocess.run([sys.executable, "-c", script], capture_output=True, text=True, env=env)
    assert done.stdout.startswith("OSError"), done.stdout + done.stderr
    assert link.is_symlink() and real.read_bytes() == old


@pytest.mark.skipif(os.name != "posix", reason="needs POSIX symlinks")
def test_a_symlink_to_a_regular_file_is_replaced_beside_it(tmp_path):
    real, link = tmp_path / "real.xlsx", tmp_path / "link.xlsx"
    real.write_bytes(b"old")
    link.symlink_to(real)
    write_worksheet([{"a": 1}], str(link))
    assert link.is_symlink() and openpyxl.load_workbook(real).active["A2"].value == 1


@pytest.mark.skipif(os.name != "posix", reason="needs POSIX symlinks")
def test_a_dangling_symlink_is_still_written_through(tmp_path):
    real, link = tmp_path / "real.xlsx", tmp_path / "link.xlsx"
    link.symlink_to(real)
    write_worksheet([{"a": 1}], str(link))
    assert link.is_symlink() and openpyxl.load_workbook(real).active["A2"].value == 1


@pytest.mark.parametrize("setter", ["set_font_size", "set_indent", "set_rotation"])
def test_format_numeric_setters_refuse_numpy_bool(setter):
    with pytest.raises(TypeError, match="expected a number, not bool"):
        getattr(Format(), setter)(np.True_)


def test_unknown_url_and_format_columns_warn_with_the_sheet():
    with warnings.catch_warnings(record=True) as seen:
        warnings.simplefilter("always")
        write_worksheet(
            [{"a": 1}],
            io.BytesIO(),
            sheet_name="S",
            column_formats={"zz": Format()},
            url_columns=["qq"],
        )
    messages = {str(w.message) for w in seen}
    assert "column_formats on sheet 'S': unknown column 'zz', skipped" in messages
    assert "url_columns on sheet 'S': unknown column 'qq', skipped" in messages


def _untouched():
    raise AssertionError("a row was read")
    yield


@pytest.mark.parametrize(
    "option, text", [("na_rep", "x" * 32_768), ("inf_value", "x" * 32_767)], ids=["na", "inf"]
)
def test_an_over_long_na_rep_or_inf_value_is_refused_up_front(option, text):
    with pytest.raises(ValueError, match=f"^{option}: a string of"):
        write_worksheet(_untouched(), io.BytesIO(), **{option: text})
    with pytest.raises(ValueError, match=f"^{option}: a string of"):
        write_worksheets([("S", _untouched())], io.BytesIO(), **{option: text})


def test_the_longest_inf_value_fits_with_its_minus(tmp_path):
    path = tmp_path / "o.xlsx"
    write_worksheet([{"a": float("-inf")}], str(path), inf_value="x" * 32_766)
    assert openpyxl.load_workbook(path).active["A2"].value == "-" + "x" * 32_766


def test_a_placeholder_in_a_cells_formula_is_refused():
    with pytest.raises(ValueError, match=r"cells: 'C1': placeholder '\{row\}' is not filled here"):
        write_worksheet([{"a": 1}], io.BytesIO(), cells={"C1": {"formula": "=A{row}"}})
    write_worksheet([{"a": 1}], io.BytesIO(), cells={"C1": {"formula": "=SUM({1,2})"}})


@pytest.mark.parametrize("option", ["columns", "index_columns"])
def test_a_str_for_a_column_list_is_a_type_error(option):
    with pytest.raises(TypeError, match=f"^{option}: a list of column names, not a str$"):
        write_worksheet([{"a": 1}], io.BytesIO(), **{option: "a"})


def test_a_str_for_a_column_list_is_a_type_error_in_write_worksheets():
    with pytest.raises(TypeError, match="^index_columns: a list of column names, not a str$"):
        write_worksheets([("S", [{"a": 1}])], io.BytesIO(), index_columns="a")
    with pytest.raises(
        TypeError, match="^columns on sheet 'S': a list of column names, not a str$"
    ):
        write_worksheets([("S", [{"a": 1}])], io.BytesIO(), columns={"S": "a"})


def test_the_csv_extension_warning_is_skipped_while_quiet(tmp_path, monkeypatch):
    quiet = contextvars.ContextVar("quiet", default=False)
    monkeypatch.setattr(rx, "_quiet_extension", quiet, raising=False)
    with pytest.warns(UserWarning, match="ends in .csv"):
        write_worksheet([{"a": 1}], str(tmp_path / "a.csv"))
    token = quiet.set(True)
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            write_worksheet([{"a": 1}], str(tmp_path / "b.csv"))
    finally:
        quiet.reset(token)
