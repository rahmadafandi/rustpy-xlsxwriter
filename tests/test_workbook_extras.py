"""Document properties, granular sheet protection and defined names.

All three are workbook-wide, like ``password``: one value applies to every
sheet a call writes, and each is refused for CSV with the same warning as the
other Excel-only options.
"""

import datetime as dt
import io
import re
import warnings
import zipfile

import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

ROWS = [{"rate": 1.5, "name": "a"}, {"rate": 2.5, "name": "b"}]


def _write(**kwargs):
    buf = io.BytesIO()
    write_worksheet(ROWS, buf, sheet_name="Data", **kwargs)
    buf.seek(0)
    return buf


def _part(buf, name):
    buf.seek(0)
    return zipfile.ZipFile(buf).read(name).decode()


# --- properties -------------------------------------------------------------


def test_properties_reach_the_file():
    buf = _write(
        properties={
            "title": "Q4 sales",
            "subject": "Revenue",
            "author": "Finance",
            "manager": "CFO",
            "company": "Acme",
            "category": "Reports",
            "keywords": "sales, q4",
            "comment": "Generated nightly",
            "status": "Final",
        }
    )
    props = openpyxl.load_workbook(buf).properties
    assert props.title == "Q4 sales"
    assert props.subject == "Revenue"
    assert props.creator == "Finance"
    assert props.category == "Reports"
    assert props.keywords == "sales, q4"
    assert props.description == "Generated nightly"
    app = _part(buf, "docProps/app.xml")
    assert "<Company>Acme</Company>" in app
    assert "<Manager>CFO</Manager>" in app


def test_custom_properties_keep_their_types():
    buf = _write(
        properties={
            "custom": {
                "Department": "Ops",
                "Year": 2026,
                "Ratio": 0.5,
                "Final": True,
                "Cutoff": dt.datetime(2026, 12, 1, 8, 30),
                "Day": dt.date(2026, 12, 2),
            }
        }
    )
    custom = _part(buf, "docProps/custom.xml")
    assert re.search(r'name="Department".*?<vt:lpwstr>Ops</vt:lpwstr>', custom)
    assert re.search(r'name="Year".*?<vt:i4>2026</vt:i4>', custom)
    assert re.search(r'name="Ratio".*?<vt:r8>0.5</vt:r8>', custom)
    assert re.search(r'name="Final".*?<vt:bool>true</vt:bool>', custom)
    assert re.search(r'name="Cutoff".*?<vt:filetime>2026-12-01T08:30:00Z', custom)
    assert re.search(r'name="Day".*?<vt:filetime>2026-12-02T00:00:00Z', custom)


def test_an_unknown_property_key_is_refused():
    with pytest.raises(ValueError, match="properties: unknown key 'titel'"):
        _write(properties={"titel": "typo"})


def test_a_custom_integer_past_32_bits_is_refused():
    with pytest.raises(ValueError, match="'Big'.*32-bit"):
        _write(properties={"custom": {"Big": 2**31}})


def test_an_unsupported_custom_value_is_refused():
    with pytest.raises(ValueError, match="'Tags'"):
        _write(properties={"custom": {"Tags": ["a", "b"]}})


@pytest.mark.parametrize("missing", ["NaT", "NA"])
def test_a_missing_custom_value_is_refused_by_name(missing):
    pd = pytest.importorskip("pandas")
    with pytest.raises(ValueError, match="'Cutoff'"):
        _write(properties={"custom": {"Cutoff": getattr(pd, missing)}})


# --- protection -------------------------------------------------------------


def test_protection_options_are_applied():
    buf = _write(protection={"format_columns": True, "sort": True, "use_autofilter": True})
    sheet = openpyxl.load_workbook(buf)["Data"]
    assert sheet.protection.sheet is True
    # In the file format a False flag means "not locked", i.e. allowed.
    assert sheet.protection.formatColumns is False
    assert sheet.protection.sort is False
    assert sheet.protection.autoFilter is False
    assert sheet.protection.formatRows is True
    assert sheet.protection.password is None


def test_protection_with_a_password():
    buf = _write(password="s3cret", protection={"format_cells": True})
    sheet = openpyxl.load_workbook(buf)["Data"]
    assert sheet.protection.sheet is True
    assert sheet.protection.formatCells is False
    assert sheet.protection.password is not None


def test_an_empty_protection_dict_protects_with_excel_defaults():
    buf = _write(protection={})
    sheet = openpyxl.load_workbook(buf)["Data"]
    assert sheet.protection.sheet is True
    assert sheet.protection.formatCells is True


def test_an_unknown_protection_key_is_refused():
    with pytest.raises(ValueError, match="protection: unknown key 'sorting'"):
        _write(protection={"sorting": True})


def test_no_protection_by_default():
    sheet = openpyxl.load_workbook(_write())["Data"]
    assert sheet.protection.sheet is False


# --- defined names ----------------------------------------------------------


def test_defined_names_global_and_local():
    buf = _write(
        defined_names={
            "Rates": "=Data!$A$2:$A$3",
            "Data!Names": "=Data!$B$2:$B$3",
        }
    )
    book = openpyxl.load_workbook(buf)
    assert book.defined_names["Rates"].attr_text == "Data!$A$2:$A$3"
    assert book["Data"].defined_names["Names"].attr_text == "Data!$B$2:$B$3"


def test_an_invalid_defined_name_is_a_value_error():
    with pytest.raises(ValueError, match="defined_names: .*'1st'"):
        _write(defined_names={"1st": "=Data!$A$1"})


# --- every entry point ------------------------------------------------------


def test_write_worksheets_applies_all_three_to_every_sheet():
    buf = io.BytesIO()
    write_worksheets(
        [("A", ROWS), ("B", ROWS)],
        buf,
        properties={"title": "Both"},
        protection={"sort": True},
        defined_names={"First": "=A!$A$2"},
    )
    book = openpyxl.load_workbook(buf)
    assert book.properties.title == "Both"
    assert all(book[name].protection.sheet and not book[name].protection.sort for name in "AB")
    assert book.defined_names["First"].attr_text == "A!$A$2"


def test_fast_excel_takes_all_three():
    buf = io.BytesIO()
    FastExcel(
        buf,
        properties={"author": "Bot"},
        protection={"format_rows": True},
        defined_names={"Top": "=S!$A$1"},
    ).sheet("S", ROWS).save()
    book = openpyxl.load_workbook(buf)
    assert book.properties.creator == "Bot"
    assert book["S"].protection.formatRows is False
    assert book.defined_names["Top"].attr_text == "S!$A$1"


@pytest.mark.parametrize("option", ["properties", "protection", "defined_names"])
def test_csv_output_warns_that_they_are_dropped(option):
    value = {"defined_names": {"X": "=S!$A$1"}}.get(
        option, {"title": "x"} if option == "properties" else {"sort": True}
    )
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        FastExcel(io.BytesIO(), output_format="csv", **{option: value}).sheet("S", ROWS).save()
    assert any(option in str(w.message) for w in caught)


def test_numpy_custom_properties_are_typed_like_python_ones():
    import numpy as np

    buf = _write(properties={"custom": {"n": np.int64(5), "f": np.float64(1.5), "b": np.True_}})
    xml = _part(buf, "docProps/custom.xml")
    assert "<vt:i4>5</vt:i4>" in xml
    assert "<vt:r8>1.5</vt:r8>" in xml
    assert "<vt:bool>true</vt:bool>" in xml


def test_an_explicit_none_for_one_sheet_turns_the_option_off():
    rows = [{"a": 1}]
    buf = io.BytesIO()
    write_worksheets(
        [("S", rows), ("T", rows)],
        buf,
        autofilter={"general": True, "S": None},
        table={"T": None},
    )
    z = zipfile.ZipFile(buf)
    assert "autoFilter" not in z.read("xl/worksheets/sheet1.xml").decode()
    assert "autoFilter" in z.read("xl/worksheets/sheet2.xml").decode()


def test_a_custom_datetime_with_microseconds_keeps_its_date():
    buf = _write(properties={"custom": {"At": dt.datetime(2024, 1, 2, 3, 4, 5, 678)}})
    custom = _part(buf, "docProps/custom.xml")
    assert "<vt:filetime>2024-01-02T03:04:05Z</vt:filetime>" in custom


def test_an_aware_custom_datetime_is_converted_to_utc():
    jakarta = dt.timezone(dt.timedelta(hours=7))
    buf = _write(properties={"custom": {"At": dt.datetime(2024, 1, 2, 12, 0, tzinfo=jakarta)}})
    custom = _part(buf, "docProps/custom.xml")
    assert "<vt:filetime>2024-01-02T05:00:00Z</vt:filetime>" in custom


@pytest.mark.parametrize("value", [float("nan"), float("inf"), float("-inf")])
def test_a_non_finite_custom_float_is_refused(value):
    with pytest.raises(ValueError, match="'Ratio'.*finite"):
        _write(properties={"custom": {"Ratio": value}})


def test_an_empty_custom_property_name_is_refused():
    with pytest.raises(ValueError, match="needs a name"):
        _write(properties={"custom": {"": 1}})
