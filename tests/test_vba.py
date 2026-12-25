"""Macros: ``vba_project`` embeds a ``vbaProject.bin``, ``buttons`` run its
macros. rust_xlsxwriter does not read the project's contents, so any bytes
show that they are carried into the file."""

import io
import os
import zipfile

import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

ROWS = [{"a": 1}]
PROJECT = b"\xd0\xcf\x11\xe0 not a real project"


@pytest.fixture
def project(tmp_path):
    path = tmp_path / "vbaProject.bin"
    path.write_bytes(PROJECT)
    return path


def test_the_project_is_embedded_as_a_macro_workbook(tmp_path, project):
    out = tmp_path / "out.xlsm"
    write_worksheet(ROWS, str(out), vba_project=str(project))
    z = zipfile.ZipFile(out)
    assert z.read("xl/vbaProject.bin") == PROJECT
    assert (
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        in z.read("[Content_Types].xml").decode()
    )


def test_a_buffer_takes_it_too(project):
    buf = io.BytesIO()
    write_worksheets([("S", ROWS)], buf, vba_project=project)
    assert zipfile.ZipFile(buf).read("xl/vbaProject.bin") == PROJECT


def test_a_path_that_is_not_xlsm_is_refused(tmp_path, project):
    with pytest.raises(ValueError, match=r"must be saved as \.xlsm"):
        write_worksheet(ROWS, str(tmp_path / "out.xlsx"), vba_project=project)
    assert not (tmp_path / "out.xlsx").exists()


def test_a_missing_project_is_an_os_error(tmp_path):
    with pytest.raises(OSError, match="vba_project"):
        write_worksheet(ROWS, str(tmp_path / "out.xlsm"), vba_project=tmp_path / "nope.bin")


def test_a_missing_project_is_file_not_found(tmp_path):
    with pytest.raises(FileNotFoundError, match="vba_project"):
        write_worksheet(ROWS, str(tmp_path / "out.xlsm"), vba_project=tmp_path / "nope.bin")


def test_a_directory_project_is_a_directory_error(tmp_path):
    # Windows refuses to open a directory as a file with "access denied".
    expected = IsADirectoryError if os.name == "posix" else PermissionError
    with pytest.raises(expected, match="vba_project"):
        write_worksheet(ROWS, str(tmp_path / "out.xlsm"), vba_project=tmp_path)


def test_buttons_name_their_macro(tmp_path, project):
    out = tmp_path / "out.xlsm"
    (
        FastExcel(str(out), vba_project=project)
        .sheet("S", ROWS, buttons=[{"macro": "say_hello", "caption": "Press", "row": 2, "col": 3}])
        .save()
    )
    z = zipfile.ZipFile(out)
    vml = next(z.read(n).decode() for n in z.namelist() if n.endswith(".vml"))
    assert "[0]!say_hello" in vml and "Press" in vml


@pytest.mark.parametrize(
    "button, match",
    [({"caption": "x"}, "needs 'macro'"), ({"macro": "m", "colour": 1}, "unknown key 'colour'")],
)
def test_bad_buttons_are_refused(button, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet(ROWS, io.BytesIO(), buttons=[button])


def test_csv_warns_that_it_is_dropped(project):
    with pytest.warns(UserWarning, match="vba_project"):
        FastExcel(io.BytesIO(), output_format="csv", vba_project=project).sheet("S", ROWS).save()


def test_two_buttons_at_one_cell_are_refused():
    with pytest.raises(ValueError, match=r"buttons\[0\] and buttons\[1\]"):
        write_worksheet(
            ROWS, io.BytesIO(), buttons=[{"macro": "a"}, {"macro": "b", "row": 0, "col": 0}]
        )


@pytest.mark.parametrize(
    "button, match",
    [
        ({"col": 20_000}, "'col' must be 0 to 16383, not 20000"),
        ({"row": 1_048_576}, "'row' must be 0 to 1048575"),
        ({"height": 4_000_000_000}, "'height' makes it 4000000000 px"),
        ({"col": 16_383}, "its default width makes it 64 px"),
    ],
)
def test_a_button_past_excels_limits_is_refused(button, match):
    with pytest.raises(ValueError, match=match):
        write_worksheet(ROWS, io.BytesIO(), buttons=[{"macro": "m", **button}])


@pytest.mark.parametrize("key", ["width", "height"])
def test_a_zero_button_size_is_refused(key):
    """The crate ignores 0 and keeps its 64 x 20 default, which also slipped
    past the edge check at the last column or row."""
    with pytest.raises(ValueError, match=rf"buttons\[0\]: '{key}' must be above 0"):
        write_worksheet(ROWS, io.BytesIO(), buttons=[{"macro": "m", key: 0, "col": 16_383}])


def test_buttons_without_a_project_warn():
    with pytest.warns(UserWarning, match="no vba_project"):
        write_worksheet(ROWS, io.BytesIO(), buttons=[{"macro": "m"}])
    with pytest.warns(UserWarning, match="no vba_project"):
        FastExcel(io.BytesIO()).sheet("S", ROWS, buttons=[{"macro": "m"}]).save()


def test_an_empty_buttons_list_does_not_warn(tmp_path):
    import warnings

    with warnings.catch_warnings():
        warnings.simplefilter("error")
        FastExcel(str(tmp_path / "out.xlsx")).sheet("S", ROWS, buttons=[]).save()
        write_worksheets([("S", ROWS)], str(tmp_path / "o2.xlsx"), buttons={"S": []})
