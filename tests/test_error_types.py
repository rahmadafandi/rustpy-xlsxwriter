"""The exception class says what kind of problem it was.

A filesystem refusal and Excel refusing the data need different handling.
Saving used to raise ``OSError`` for both, while the same kinds of failure
caught at write time raised ``RuntimeError``.
"""

import io
import os

import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet
from test_notes_images import _png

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
        pytest.param(
            lambda f: f.sheet("S", [{"a": "x" * 40_000}]),
            "32,767",
            id="string_too_long",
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


def test_excel_errors_are_not_os_errors(tmp_path):
    """The class is what changed, not the message."""
    with pytest.raises(Exception) as caught:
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
        write(str(tmp_path / "missing" / "out.csv"))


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
