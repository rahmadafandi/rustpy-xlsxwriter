"""Header-cell notes and cell-anchored images.

Both are drawings rather than cell values, which is why neither takes the
sheet out of constant-memory mode the way a row group has to — asserted
below, since that was worth confirming rather than assuming.
"""

import re
import struct
import zipfile
import zlib

import openpyxl
import pytest

from rustpy_xlsxwriter import FastExcel, write_worksheet, write_worksheets

ROWS = [{"revenue": 1, "sku": "a"}, {"revenue": 2, "sku": "b"}]


def _png(width=8, height=8, colour=b"\xff\x00\x00"):
    """A minimal valid PNG, so the tests need no binary fixture on disk."""

    def chunk(tag, data):
        body = tag + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + colour * width for _ in range(height))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", header)
        + chunk(b"IDAT", zlib.compress(raw))
        + chunk(b"IEND", b"")
    )


def _write(tmp_path, **kwargs):
    path = tmp_path / "n.xlsx"
    write_worksheet(ROWS, str(path), **kwargs)
    return path


def _parts(path, needle):
    return [n for n in zipfile.ZipFile(path).namelist() if needle in n]


# --- notes ------------------------------------------------------------------


def test_note_lands_on_the_header_cell(tmp_path):
    ws = openpyxl.load_workbook(_write(tmp_path, notes={"revenue": "Net of returns"})).active
    assert ws["A1"].comment is not None
    assert "Net of returns" in ws["A1"].comment.text


def test_note_picks_the_named_column(tmp_path):
    ws = openpyxl.load_workbook(_write(tmp_path, notes={"sku": "Internal code"})).active
    assert ws["A1"].comment is None
    assert "Internal code" in ws["B1"].comment.text


def test_note_follows_header_row(tmp_path):
    ws = openpyxl.load_workbook(_write(tmp_path, notes={"revenue": "hi"}, header_row=2)).active
    assert ws["A3"].comment is not None


def test_note_dict_form_sets_the_author(tmp_path):
    ws = openpyxl.load_workbook(
        _write(tmp_path, notes={"revenue": {"text": "hi", "author": "ops"}})
    ).active
    assert ws["A1"].comment.author == "ops"


@pytest.mark.parametrize(
    "note", ["hi", {"text": "hi"}, {"text": "hi", "author": "ops"}], ids=["str", "dict", "author"]
)
def test_note_text_is_only_what_was_given(tmp_path, note):
    """No "Author:" first line; the author is metadata, as with note_columns."""
    ws = openpyxl.load_workbook(_write(tmp_path, notes={"revenue": note})).active
    assert ws["A1"].comment.text == "hi"


def test_note_survives_constant_memory(tmp_path):
    """It is stored beside the cell data, but the default writer keeps it."""
    assert _parts(_write(tmp_path, notes={"revenue": "hi"}), "comments")


def test_note_unknown_column_warns(tmp_path):
    with pytest.warns(UserWarning, match="notes on sheet 'Sheet1': unknown column 'nope'"):
        path = _write(tmp_path, notes={"nope": "hi"})
    assert not _parts(path, "comments")


def test_note_unknown_key_raises(tmp_path):
    with pytest.raises(ValueError, match=r"notes\['revenue'\]: unknown key 'colour'"):
        _write(tmp_path, notes={"revenue": {"text": "hi", "colour": "red"}})


def test_note_dict_needs_text(tmp_path):
    with pytest.raises(ValueError, match="'revenue' needs 'text'"):
        _write(tmp_path, notes={"revenue": {"author": "ops"}})


def test_notes_must_be_a_dict(tmp_path):
    with pytest.raises(ValueError, match="notes must be a dict keyed by column name"):
        _write(tmp_path, notes=["revenue"])


WIDE = [{f"c{i}": i for i in range(16_384)}]


# The crate draws a header note one column right of its cell, or three left on
# the last three columns, so the edge check has to start there, not at A1.
@pytest.mark.parametrize(
    "column, note, ok",
    [
        ("c16380", {"text": "hi", "width": 300}, False),
        ("c16383", {"text": "hi", "width": 300}, False),
        ("c16383", {"text": "hi", "width": 100}, True),
        ("c16383", "hi", True),
    ],
)
def test_note_edge_check_follows_the_note(tmp_path, column, note, ok):
    path = tmp_path / "n.xlsx"
    if ok:
        write_worksheet(WIDE, str(path), notes={column: note})
    else:
        with pytest.raises(ValueError, match=r"notes\['c\d+'\]: 'width'.*last column"):
            write_worksheet(WIDE, str(path), notes={column: note})


def test_note_edge_check_follows_the_header_row(tmp_path):
    with pytest.raises(ValueError, match="'height'.*last row"):
        write_worksheet(
            ROWS[:1],
            str(tmp_path / "n.xlsx"),
            notes={"revenue": {"text": "hi", "height": 200}},
            header_row=1_048_574,
        )


# --- images -----------------------------------------------------------------


def test_image_from_a_path(tmp_path):
    logo = tmp_path / "logo.png"
    logo.write_bytes(_png())
    path = _write(tmp_path, images=[{"path": str(logo), "row": 0, "col": 3}])
    assert _parts(path, "media") == ["xl/media/image1.png"]
    assert _parts(path, "drawings/drawing1.xml")


def test_image_from_bytes(tmp_path):
    """What a web handler has: a logo in memory with no file to point at."""
    path = _write(tmp_path, images=[{"data": _png(), "row": 0, "col": 0}])
    assert _parts(path, "media") == ["xl/media/image1.png"]


def test_identical_images_are_stored_once(tmp_path):
    same = _png()
    path = _write(
        tmp_path,
        images=[{"data": same, "row": 0, "col": 0}, {"data": same, "row": 5, "col": 0}],
    )
    assert len(_parts(path, "media")) == 1


def test_different_images_are_both_stored(tmp_path):
    path = _write(
        tmp_path,
        images=[
            {"data": _png(colour=b"\xff\x00\x00"), "row": 0, "col": 0},
            {"data": _png(colour=b"\x00\xff\x00"), "row": 5, "col": 0},
        ],
    )
    assert len(_parts(path, "media")) == 2


def test_image_survives_constant_memory(tmp_path):
    """A drawing anchored to a cell, not a cell write — nothing to revisit."""
    assert _parts(_write(tmp_path, images=[{"data": _png()}]), "media")


def test_image_scale_and_alt_text_are_accepted(tmp_path):
    path = _write(
        tmp_path,
        images=[{"data": _png(), "scale": 0.5, "alt_text": "Company logo"}],
    )
    drawing = zipfile.ZipFile(path).read("xl/drawings/drawing1.xml").decode()
    assert "Company logo" in drawing


def test_image_fit_to_cell(tmp_path):
    path = _write(
        tmp_path,
        images=[{"data": _png(), "fit_to_cell": True, "keep_aspect_ratio": False}],
    )
    assert _parts(path, "media")


def test_keep_aspect_ratio_without_fit_to_cell_raises(tmp_path):
    """It would be accepted and then do nothing, which is the worse outcome."""
    with pytest.raises(ValueError, match="only applies with 'fit_to_cell'"):
        _write(tmp_path, images=[{"data": _png(), "keep_aspect_ratio": True}])


def test_path_and_data_together_raise(tmp_path):
    logo = tmp_path / "logo.png"
    logo.write_bytes(_png())
    with pytest.raises(ValueError, match="give 'path' or 'data', not both"):
        _write(tmp_path, images=[{"path": str(logo), "data": _png()}])


def test_image_needs_a_source(tmp_path):
    with pytest.raises(ValueError, match="needs 'path' or 'data'"):
        _write(tmp_path, images=[{"row": 0}])


def test_image_unknown_key_raises(tmp_path):
    with pytest.raises(ValueError, match=r"images\[0\]: unknown key 'width'"):
        _write(tmp_path, images=[{"data": _png(), "width": 10}])


def test_image_index_is_named_in_the_error(tmp_path):
    with pytest.raises(ValueError, match=r"images\[1\]: needs 'path' or 'data'"):
        _write(tmp_path, images=[{"data": _png()}, {"row": 2}])


def test_missing_file_raises(tmp_path):
    with pytest.raises(
        FileNotFoundError, match=r"^\[(Errno|WinError) \d+\] images\[0\]: cannot read "
    ):
        _write(tmp_path, images=[{"path": str(tmp_path / "nope.png")}])


def test_images_must_be_a_list(tmp_path):
    with pytest.raises(ValueError, match="each image must be a dict"):
        _write(tmp_path, images=["logo.png"])


# --- every entry point ------------------------------------------------------


def test_multi_sheet_is_keyed_by_sheet_name(tmp_path):
    path = tmp_path / "multi.xlsx"
    write_worksheets(
        [("A", ROWS), ("B", ROWS)],
        str(path),
        notes={"A": {"revenue": "only on A"}},
        images={"A": [{"data": _png()}]},
    )
    book = openpyxl.load_workbook(path)
    assert book["A"]["A1"].comment is not None
    assert book["B"]["A1"].comment is None


def test_builder(tmp_path):
    path = tmp_path / "b.xlsx"
    FastExcel(path).sheet("S", ROWS, notes={"revenue": "hi"}, images=[{"data": _png()}]).save()
    assert _parts(path, "media")
    assert openpyxl.load_workbook(path).active["A1"].comment is not None


def test_two_images_at_one_cell_are_refused(tmp_path):
    with pytest.raises(ValueError, match=r"images\[0\] and images\[1\] are both at row 2, col 1"):
        _write(
            tmp_path,
            images=[{"data": _png(), "row": 2, "col": 1}, {"data": _png(), "row": 2, "col": 1}],
        )


@pytest.mark.parametrize("key", ["width", "height"])
def test_a_negative_note_size_is_a_value_error(tmp_path, key):
    with pytest.raises(ValueError, match=f"'{key}' is out of range: -5"):
        _write(tmp_path, notes={"revenue": {"text": "x", key: -5}})


@pytest.mark.parametrize("key", ["width", "height"])
def test_a_zero_note_size_is_refused(tmp_path, key):
    with pytest.raises(ValueError, match=rf"notes\['revenue'\]: '{key}' must be above 0"):
        _write(tmp_path, notes={"revenue": {"text": "x", key: 0}})


def test_a_note_too_tall_for_the_sheet_is_refused(tmp_path):
    with pytest.raises(ValueError, match="'height' makes it 4000000000 px"):
        _write(tmp_path, notes={"revenue": {"text": "x", "height": 4_000_000_000}})


@pytest.mark.parametrize(
    "image, match",
    [
        ({"scale": float("inf")}, "'scale' must be a finite number above 0, not inf"),
        ({"scale": 1e12}, "'scale' makes it"),
        ({"scale_x": float("nan")}, "'scale_x' must be a finite number above 0, not NaN"),
        ({"scale_y": 0}, "'scale_y' must be a finite number above 0, not 0"),
        ({"scale": -1}, "'scale' must be a finite number above 0"),
        ({"scale_y": 1e9}, "'scale_y' makes it"),
        ({"row": 1_048_576}, "'row' must be 0 to 1048575, not 1048576"),
        ({"col": 16_384}, "'col' must be 0 to 16383, not 16384"),
    ],
)
def test_an_image_past_excels_limits_is_refused(tmp_path, image, match):
    with pytest.raises(ValueError, match=match):
        _write(tmp_path, images=[{"data": _png(), **image}])


@pytest.mark.parametrize("key", ["scale", "scale_x", "scale_y"])
def test_a_scale_with_fit_to_cell_is_refused(tmp_path, key):
    with pytest.raises(ValueError, match=f"'{key}' does nothing with 'fit_to_cell'"):
        _write(tmp_path, images=[{"data": _png(), key: 0.25, "fit_to_cell": True}])


@pytest.mark.parametrize(
    "image, match",
    [
        # Only scale_x given: the height is the image's own.
        ({"data": _png(8, 40), "row": 1_048_575, "scale_x": 2}, "the image's own size makes it"),
        ({"data": _png(8, 40), "row": 1_048_575}, "the image's own size makes it"),
        ({"data": _png(8, 40), "row": 1_048_575, "scale": 1}, "'scale' makes it"),
    ],
)
def test_the_size_error_names_what_set_the_size(tmp_path, image, match):
    with pytest.raises(ValueError, match=match):
        _write(tmp_path, images=[image])


FIT = {"data": _png(), "fit_to_cell": True, "keep_aspect_ratio": False}


@pytest.mark.parametrize(
    "image",
    [
        # Exact multiples of the cell end at offset 0 of the next cell.
        {"data": _png(128, 40), "row": 1_048_573, "col": 16_382},
        {"data": _png(64, 20), "row": 1_048_575, "col": 16_383},
    ],
)
def test_an_exact_multiple_of_the_cell_past_the_edge_is_refused(tmp_path, image):
    with pytest.raises(ValueError, match="reaches past Excel's last"):
        _write(tmp_path, images=[image])


@pytest.mark.parametrize(
    "image",
    [
        {"data": _png(127, 39), "row": 1_048_573, "col": 16_382},
        # Fitted by height, so it fills the row but not the last column.
        {**FIT, "data": _png(8, 40), "keep_aspect_ratio": True, "row": 0, "col": 16_383},
    ],
)
def test_a_drawing_that_ends_in_the_last_cell_is_allowed(tmp_path, image):
    path = _write(tmp_path, images=[image])
    drawing = zipfile.ZipFile(path).read("xl/drawings/drawing1.xml").decode()
    to = re.search(r"<xdr:to><xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>", drawing)
    assert int(to.group(1)) <= 16_383 and int(to.group(2)) <= 1_048_575


@pytest.mark.parametrize(
    "image, axis",
    [
        ({**FIT, "row": 1_048_575, "col": 16_383}, "width, which reaches past Excel's last column"),
        ({**FIT, "data": _png(8, 40), "keep_aspect_ratio": True, "row": 1_048_575}, "height"),
    ],
)
def test_a_fitted_image_that_fills_the_last_cell_is_refused(tmp_path, image, axis):
    # The crate ends an image that fills its cell at offset 0 of the next one.
    with pytest.raises(ValueError, match=f"'fit_to_cell' fills its cell's {axis}"):
        _write(tmp_path, images=[image])


@pytest.mark.parametrize(
    "kwargs, what",
    [
        ({"column_widths": {"revenue": 0}}, "column is hidden or 0 wide"),
        ({"column_widths": [0]}, "column is hidden or 0 wide"),
        ({"column_width": 0}, "column is hidden or 0 wide"),
        ({"column_width": 0.01}, "column is hidden or 0 wide"),
        ({"row_heights": {1: 0}}, "row is hidden or 0 high"),
        (
            {"outline": {"columns": [{"from": "revenue", "to": "revenue", "collapsed": True}]}},
            "column is hidden or 0 wide",
        ),
        (
            {"outline": {"rows": [{"from": 1, "to": 2, "collapsed": True}]}},
            "row is hidden or 0 high",
        ),
    ],
)
def test_fit_to_cell_on_a_hidden_or_empty_cell_is_refused(tmp_path, kwargs, what):
    # The crate would keep the image's own size there.
    with pytest.raises(
        ValueError,
        match=rf"images\[0\] at row 1, col 0: 'fit_to_cell' has no cell to fit to, its {what}",
    ):
        _write(tmp_path, images=[{**FIT, "data": _png(2000, 1000), "row": 1}], **kwargs)


def test_fit_to_cell_on_the_last_cell_with_no_height_is_refused(tmp_path):
    image = {**FIT, "data": _png(2000, 1000), "row": 1_048_575, "col": 16_383}
    with pytest.raises(ValueError, match="row is hidden or 0 high"):
        _write(tmp_path, images=[image], row_heights={1_048_575: 0})


def test_fit_to_cell_beside_a_hidden_cell_still_fits(tmp_path):
    path = _write(
        tmp_path,
        images=[{**FIT, "row": 1, "col": 1}],
        column_widths={"revenue": 0},
        row_heights={2: 0},
    )
    assert _extent(path) == (64, 20)


def _extent(path):
    drawing = zipfile.ZipFile(path).read("xl/drawings/drawing1.xml").decode()
    cx, cy = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', drawing).groups()
    return int(cx) // 9525, int(cy) // 9525


def test_fit_to_cell_takes_the_row_height_and_column_width(tmp_path):
    path = _write(tmp_path, images=[FIT], row_heights={0: 60}, column_width=40)
    assert _extent(path) == (285, 80)


def test_fit_to_cell_takes_the_autofit_width(tmp_path):
    rows = [{"revenue": "a long piece of text to widen the column"}]
    path = tmp_path / "n.xlsx"
    write_worksheet(rows, str(path), images=[FIT], autofit=True)
    width, height = _extent(path)
    assert width > 200 and height == 20


def test_fit_to_cell_in_a_column_wider_than_excels_max(tmp_path):
    def extent(width):
        path = tmp_path / "w.xlsx"
        write_worksheet(ROWS, str(path), column_widths={"revenue": width}, images=[FIT])
        return _extent(path)

    assert extent(1e10) == extent(255)
