"""Merged cells, row heights, row formats and alternating row colours."""

import datetime

import openpyxl
import pytest
from conftest import Positional, StubSeries

from rustpy_xlsxwriter import FastExcel, Format, write_worksheet, write_worksheets

BAND = "#F2F2F2"
BAND_ARGB = "FFF2F2F2"
NO_FILL = "00000000"


def _records(n=6):
    return [
        {
            "name": f"n{i}",
            "score": i + 0.5,
            "count": i,
            "ok": i % 2 == 0,
            "when": datetime.datetime(2026, 1, i + 1, 12, 0, 0),
        }
        for i in range(n)
    ]


def _fills(ws, row, ncols):
    return [ws.cell(row=row, column=c).fill.fgColor.rgb for c in range(1, ncols + 1)]


# --- merged cells ---------------------------------------------------------


def test_merge_range_banner_above_header(tmp_path):
    path = tmp_path / "crosstab.xlsx"
    banner = Format().set_bold().set_align("center")
    write_worksheet(
        [{"region": "North", "male": 1, "female": 2}],
        str(path),
        sheet_name="X",
        header_row=1,
        merge_ranges=[(0, 1, 0, 2, "Gender", banner)],
    )

    ws = openpyxl.load_workbook(path)["X"]
    assert [str(r) for r in ws.merged_cells.ranges] == ["B1:C1"]
    assert ws["B1"].value == "Gender"
    # Header pushed down to row 2 (1-based), data to row 3.
    assert [c.value for c in ws[2]] == ["region", "male", "female"]
    assert [c.value for c in ws[3]] == ["North", 1, 2]


def test_merge_without_format_is_allowed(tmp_path):
    path = tmp_path / "plain-merge.xlsx"
    write_worksheet(
        [{"a": 1}],
        str(path),
        header_row=1,
        merge_ranges=[(0, 0, 0, 1, "Banner")],
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["A1"].value == "Banner"


def test_merge_overlapping_header_raises(tmp_path):
    """The silent-data-loss case: constant memory cannot merge a flushed row."""
    with pytest.raises(ValueError, match="header row is 0"):
        write_worksheet(
            [{"a": 1}],
            str(tmp_path / "bad.xlsx"),
            merge_ranges=[(0, 0, 0, 1, "Banner")],
        )


def test_merge_reaching_data_rows_raises(tmp_path):
    with pytest.raises(ValueError, match="raise header_row to at least 3"):
        write_worksheet(
            [{"a": 1}],
            str(tmp_path / "bad.xlsx"),
            header_row=1,
            merge_ranges=[(0, 0, 2, 1, "Tall banner")],
        )


def test_inverted_merge_raises(tmp_path):
    with pytest.raises(ValueError, match="inverted"):
        write_worksheet(
            [{"a": 1}],
            str(tmp_path / "bad.xlsx"),
            header_row=2,
            merge_ranges=[(1, 0, 0, 1, "Backwards")],
        )


def test_merge_wrong_arity_raises(tmp_path):
    with pytest.raises(ValueError, match="5 or 6 items"):
        write_worksheet(
            [{"a": 1}],
            str(tmp_path / "bad.xlsx"),
            header_row=1,
            merge_ranges=[(0, 0, 0, 1)],
        )


@pytest.mark.parametrize("buffered", [False, True])
def test_merge_value_keeps_its_type(tmp_path, buffered):
    """None used to be written as the text "None", and a number as text."""
    path = tmp_path / "typed-merge.xlsx"
    write_worksheet(
        [{"a": 1, "b": 2}],
        str(path),
        header_row=3,
        # dedupe_strings buffers the sheet; without it the merges go through
        # constant-memory mode, which must still reach the first cell.
        dedupe_strings=buffered,
        merge_ranges=[
            (0, 0, 1, 1, None),
            (0, 2, 1, 3, 42.5, Format().set_bold()),
            (2, 0, 2, 1, True),
        ],
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["A1"].value in (None, "")
    assert ws["C1"].value == 42.5 and ws["C1"].data_type == "n"
    assert ws["C1"].font.b
    assert ws["A3"].value is True
    assert len(ws.merged_cells.ranges) == 3


# --- row heights and row formats -----------------------------------------


def test_row_heights_and_row_formats(tmp_path):
    path = tmp_path / "rows.xlsx"
    write_worksheet(
        _records(3),
        str(path),
        row_heights={0: 40.0, 2: 30.0},
        row_formats={0: Format().set_border_bottom("thin")},
    )

    ws = openpyxl.load_workbook(path).active
    assert ws.row_dimensions[1].height == pytest.approx(40.0, abs=0.5)
    assert ws.row_dimensions[3].height == pytest.approx(30.0, abs=0.5)
    assert ws["A1"].border.bottom.style == "thin"


def test_row_height_survives_row_format_on_same_row(tmp_path):
    """A height and a format on the same row both stick."""
    path = tmp_path / "both.xlsx"
    write_worksheet(
        _records(2),
        str(path),
        row_heights={0: 44.0},
        row_formats={0: Format().set_bold()},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws.row_dimensions[1].height == pytest.approx(44.0, abs=0.5)
    assert ws["A1"].font.bold


@pytest.mark.parametrize("height", [-5, float("nan"), float("inf"), 409.5])
def test_a_row_height_outside_excel_range_raises(tmp_path, height):
    """NaN used to hide the row, and inf or 500 wrote a height Excel lacks."""
    with pytest.raises(ValueError, match=r"row_heights\[1\] must be a height from 0 to 409"):
        write_worksheet([{"a": 1}], str(tmp_path / "bad.xlsx"), row_heights={1: height})


def test_row_formats_rejects_non_format(tmp_path):
    with pytest.raises(ValueError, match="must be Format objects"):
        write_worksheet([{"a": 1}], str(tmp_path / "bad.xlsx"), row_formats={0: "bold"})


# --- banded rows ----------------------------------------------------------


def test_banded_rows_shade_every_other_data_row(tmp_path):
    path = tmp_path / "banded.xlsx"
    write_worksheet(_records(4), str(path), banded_rows=BAND)

    ws = openpyxl.load_workbook(path).active
    assert _fills(ws, 1, 5) == [NO_FILL] * 5  # header untouched
    assert _fills(ws, 2, 5) == [NO_FILL] * 5  # first data row unshaded
    assert _fills(ws, 3, 5) == [BAND_ARGB] * 5
    assert _fills(ws, 4, 5) == [NO_FILL] * 5
    assert _fills(ws, 5, 5) == [BAND_ARGB] * 5


def test_banding_covers_formatted_and_typed_cells(tmp_path):
    """The regression this feature exists for.

    A cell written with its own format ignores the row's, so banding done via
    ``set_row_format`` leaves holes in exactly the columns that carry a number
    format. Every column here has a different write path — float, int, bool,
    datetime, string, plus an explicit column format.
    """
    path = tmp_path / "holes.xlsx"
    write_worksheet(
        _records(4),
        str(path),
        float_format="0.00",
        banded_rows=BAND,
        column_formats={"count": Format().set_num_format("#,##0")},
    )

    ws = openpyxl.load_workbook(path).active
    for row in (3, 5):
        assert _fills(ws, row, 5) == [BAND_ARGB] * 5, f"hole in row {row}"


def test_banding_preserves_number_formats(tmp_path):
    path = tmp_path / "fmt.xlsx"
    write_worksheet(
        _records(4),
        str(path),
        float_format="0.00",
        banded_rows=BAND,
        column_formats={"count": Format().set_num_format("#,##0")},
    )
    ws = openpyxl.load_workbook(path).active
    # Column formats survive on both plain and banded rows.
    for row in (2, 3):
        assert ws.cell(row=row, column=2).number_format == "0.00"
        assert ws.cell(row=row, column=3).number_format == "#,##0"


def test_banding_preserves_values(tmp_path):
    path = tmp_path / "vals.xlsx"
    records = _records(4)
    write_worksheet(records, str(path), banded_rows=BAND)

    ws = openpyxl.load_workbook(path).active
    for idx, rec in enumerate(records):
        row = idx + 2
        assert ws.cell(row=row, column=1).value == rec["name"]
        assert ws.cell(row=row, column=2).value == pytest.approx(rec["score"])
        assert ws.cell(row=row, column=3).value == rec["count"]
        assert ws.cell(row=row, column=4).value == rec["ok"]
        assert ws.cell(row=row, column=5).value == rec["when"]


def test_banding_offset_by_header_row(tmp_path):
    """Banding counts from the first data row, not from sheet row 0."""
    path = tmp_path / "offset.xlsx"
    write_worksheet(
        _records(4),
        str(path),
        header_row=2,
        merge_ranges=[(0, 0, 0, 1, "Banner")],
        banded_rows=BAND,
    )
    ws = openpyxl.load_workbook(path).active
    assert _fills(ws, 4, 5) == [NO_FILL] * 5  # first data row
    assert _fills(ws, 5, 5) == [BAND_ARGB] * 5


def test_bad_band_colour_raises(tmp_path):
    with pytest.raises(ValueError):
        write_worksheet([{"a": 1}], str(tmp_path / "bad.xlsx"), banded_rows="not-a-colour")


def test_bad_band_colour_raises_without_rows_too(tmp_path):
    """It used to be parsed only once there was a row to band."""
    with pytest.raises(ValueError, match="banded_rows: invalid color 'nope'"):
        write_worksheet([], str(tmp_path / "bad.xlsx"), banded_rows="nope")


# --- builder + multi-sheet ------------------------------------------------


def test_fastexcel_row_layout(tmp_path):
    path = tmp_path / "builder.xlsx"
    (
        FastExcel(str(path))
        .sheet(
            "Report",
            _records(4),
            header_row=1,
            merge_ranges=[(0, 1, 0, 2, "Metrics")],
            row_heights={1: 28.0},
            row_formats={1: Format().set_border_bottom("thin")},
            banded_rows=BAND,
        )
        .save()
    )

    ws = openpyxl.load_workbook(path)["Report"]
    assert [str(r) for r in ws.merged_cells.ranges] == ["B1:C1"]
    assert ws.row_dimensions[2].height == pytest.approx(28.0, abs=0.5)
    assert ws["A2"].border.bottom.style == "thin"
    assert _fills(ws, 4, 5) == [BAND_ARGB] * 5


def test_multi_sheet_layout_is_per_sheet(tmp_path):
    path = tmp_path / "multi.xlsx"
    write_worksheets(
        [("Banded", _records(4)), ("Plain", _records(4))],
        str(path),
        banded_rows={"Banded": BAND},
    )

    wb = openpyxl.load_workbook(path)
    assert _fills(wb["Banded"], 3, 5) == [BAND_ARGB] * 5
    assert _fills(wb["Plain"], 3, 5) == [NO_FILL] * 5


def test_multi_sheet_general_key_applies_to_all(tmp_path):
    path = tmp_path / "general.xlsx"
    write_worksheets(
        [("A", _records(4)), ("B", _records(4))],
        str(path),
        banded_rows={"general": BAND},
    )
    wb = openpyxl.load_workbook(path)
    for name in ("A", "B"):
        assert _fills(wb[name], 3, 5) == [BAND_ARGB] * 5


def test_layout_defaults_unchanged(tmp_path):
    """No layout arguments must leave output exactly as before."""
    plain = tmp_path / "plain.xlsx"
    write_worksheet(_records(4), str(plain))
    ws = openpyxl.load_workbook(plain).active
    assert [c.value for c in ws[1]] == ["name", "score", "count", "ok", "when"]
    assert _fills(ws, 2, 5) == [NO_FILL] * 5
    assert not ws.merged_cells.ranges


# --- DataFrame paths ------------------------------------------------------
# Records, Arrow, Pandas and Polars each write cells through a different code
# path, so banding has to be asserted on all of them, not just Records.


@pytest.mark.parametrize("frame", ["pandas", "polars"])
def test_banding_on_dataframe_paths(tmp_path, frame):
    mod = pytest.importorskip(frame)
    data = {
        "name": ["a", "b", "c", "d"],
        "score": [1.5, 2.5, 3.5, 4.5],
        "count": [1, 2, 3, 4],
    }
    df = mod.DataFrame(data)

    path = tmp_path / f"{frame}.xlsx"
    write_worksheet(df, str(path), float_format="0.00", banded_rows=BAND)

    ws = openpyxl.load_workbook(path).active
    assert [c.value for c in ws[1]] == ["name", "score", "count"]
    assert _fills(ws, 2, 3) == [NO_FILL] * 3
    assert _fills(ws, 3, 3) == [BAND_ARGB] * 3, f"{frame}: hole on banded row"
    assert _fills(ws, 5, 3) == [BAND_ARGB] * 3
    assert ws.cell(row=3, column=2).value == pytest.approx(2.5)


@pytest.mark.parametrize("frame", ["pandas", "polars"])
def test_header_row_offset_on_dataframe_paths(tmp_path, frame):
    mod = pytest.importorskip(frame)
    df = mod.DataFrame({"a": [1, 2], "b": [3, 4]})

    path = tmp_path / f"{frame}-offset.xlsx"
    write_worksheet(
        df,
        str(path),
        header_row=1,
        merge_ranges=[(0, 0, 0, 1, "Banner")],
    )

    ws = openpyxl.load_workbook(path).active
    assert ws["A1"].value == "Banner"
    assert [c.value for c in ws[2]] == ["a", "b"]
    assert [c.value for c in ws[3]] == [1, 3]


def test_banding_on_datetime_dataframe_column(tmp_path):
    """Datetimes rely on a column format, which cannot alternate per row."""
    pd = pytest.importorskip("pandas")
    df = pd.DataFrame(
        {
            "when": pd.to_datetime(["2026-01-01", "2026-01-02", "2026-01-03", "2026-01-04"]),
            "n": [1, 2, 3, 4],
        }
    )
    path = tmp_path / "dt.xlsx"
    write_worksheet(df, str(path), banded_rows=BAND)

    ws = openpyxl.load_workbook(path).active
    assert _fills(ws, 3, 2) == [BAND_ARGB] * 2
    assert _fills(ws, 5, 2) == [BAND_ARGB] * 2
    assert ws.cell(row=3, column=1).value == datetime.datetime(2026, 1, 2)
    # The datetime number format must survive the banding.
    assert "yyyy" in ws.cell(row=3, column=1).number_format


class _FakeFrame(Positional):
    """Pandas-shaped object without ``__arrow_c_stream__``.

    Modern pandas and Polars both expose the Arrow stream, so the
    ``write_dataframe`` fallback is unreachable through them. This stands in
    for the old-pandas / exotic-dtype case that path actually exists for.
    """

    class _Dtype:
        def __init__(self, kind):
            self.kind = kind

    _Series = StubSeries

    def __init__(self, data, kinds):
        self._data = data
        self.columns = list(data)
        self.dtypes = [self._Dtype(k) for k in kinds]

    def __len__(self):
        return len(next(iter(self._data.values())))

    def __getitem__(self, key):
        return self._Series(self._data[key])


def test_banding_on_dataframe_fallback_path(tmp_path):
    df = _FakeFrame(
        {
            "name": ["a", "b", "c", "d"],
            "score": [1.5, 2.5, 3.5, 4.5],
            "count": [1, 2, 3, 4],
            "ok": [True, False, True, False],
            "when": [datetime.datetime(2026, 1, d + 1) for d in range(4)],
        },
        kinds=["O", "f", "i", "b", "M"],
    )

    path = tmp_path / "fallback.xlsx"
    write_worksheet(df, str(path), float_format="0.00", banded_rows=BAND)

    ws = openpyxl.load_workbook(path).active
    assert [c.value for c in ws[1]] == ["name", "score", "count", "ok", "when"]
    assert _fills(ws, 2, 5) == [NO_FILL] * 5
    assert _fills(ws, 3, 5) == [BAND_ARGB] * 5
    assert _fills(ws, 5, 5) == [BAND_ARGB] * 5
    assert ws.cell(row=3, column=1).value == "b"
    assert ws.cell(row=3, column=2).value == pytest.approx(2.5)
    assert ws.cell(row=3, column=4).value is False
    assert ws.cell(row=3, column=5).value == datetime.datetime(2026, 1, 2)


@pytest.mark.parametrize("path_kind", ["records", "fallback", "arrow"])
def test_banding_keeps_column_formats_on_text_and_bools(tmp_path, path_kind):
    """A string or bool cell on a band row used to take only the band fill,
    dropping its column format there."""
    data = {"name": ["a", "b", "c"], "ok": [True, False, True]}
    if path_kind == "records":
        src = [dict(zip(data, row, strict=True)) for row in zip(*data.values(), strict=True)]
    elif path_kind == "fallback":
        src = _FakeFrame(data, kinds=["O", "b"])
    else:
        src = pytest.importorskip("polars").DataFrame(data)
    path = tmp_path / "fmt.xlsx"
    write_worksheet(
        src,
        str(path),
        banded_rows=BAND,
        column_formats={"name": Format().set_bold(), "ok": Format().set_italic()},
    )
    ws = openpyxl.load_workbook(path).active
    assert _fills(ws, 3, 2) == [BAND_ARGB] * 2
    for row in (2, 3, 4):
        assert ws.cell(row=row, column=1).font.b, (path_kind, row)
        assert ws.cell(row=row, column=2).font.i, (path_kind, row)


def test_header_row_offset_on_dataframe_fallback_path(tmp_path):
    df = _FakeFrame({"a": [1, 2], "b": [3, 4]}, kinds=["i", "i"])
    path = tmp_path / "fallback-offset.xlsx"
    write_worksheet(df, str(path), header_row=1, merge_ranges=[(0, 0, 0, 1, "Banner")])
    ws = openpyxl.load_workbook(path).active
    assert ws["A1"].value == "Banner"
    assert [c.value for c in ws[2]] == ["a", "b"]
    assert [c.value for c in ws[3]] == [1, 3]


def test_row_options_survive_cells_on_several_title_rows(tmp_path):
    # Constant-memory mode reads a row's options when it flushes the row,
    # so they must be set before the cells above the header are written.
    path = tmp_path / "titles.xlsx"
    write_worksheet(
        _records(2),
        str(path),
        header_row=3,
        cells={"A1": "Title", "A2": "Sub"},
        merge_ranges=[(2, 0, 2, 1, "Band", None)],
        row_heights={0: 30.0, 1: 20.0, 4: 25.0},
        row_formats={1: Format().set_border_bottom("thin")},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws.row_dimensions[1].height == pytest.approx(30.0, abs=0.5)
    assert ws.row_dimensions[2].height == pytest.approx(20.0, abs=0.5)
    assert ws.row_dimensions[5].height == pytest.approx(25.0, abs=0.5)
    assert ws["A1"].value == "Title" and ws["A3"].value == "Band"


def test_a_merged_date_with_a_format_keeps_its_date_format(tmp_path):
    path = tmp_path / "m.xlsx"
    write_worksheet(
        _records(1),
        str(path),
        header_row=2,
        merge_ranges=[(0, 0, 0, 2, datetime.date(2026, 1, 1), Format().set_align("center"))],
    )
    cell = openpyxl.load_workbook(path).active["A1"]
    assert cell.value == datetime.datetime(2026, 1, 1)
    assert cell.number_format == "yyyy-mm-dd"
    assert cell.alignment.horizontal == "center"


def test_a_merge_value_of_another_type_is_written_as_its_text(tmp_path):
    import uuid

    value = uuid.UUID(int=1)
    path = tmp_path / "m.xlsx"
    write_worksheet(_records(1), str(path), header_row=2, merge_ranges=[(0, 0, 0, 2, value)])
    assert openpyxl.load_workbook(path).active["A1"].value == str(value)


def _dated(kind, n=5):
    cols = {
        "d": [datetime.datetime(2024, 1, i + 1) for i in range(n)],
        "x": list(range(n)),
    }
    if kind == "records":
        return [dict(zip(cols, row, strict=True)) for row in zip(*cols.values(), strict=True)]
    return pytest.importorskip(kind).DataFrame(cols)


@pytest.mark.parametrize("kind", ["records", "pandas", "polars"])
@pytest.mark.parametrize("buffered", [False, True])
def test_a_formatted_row_with_a_height_or_group_keeps_its_dates(tmp_path, kind, buffered):
    """A date takes its number format from the column format merged with the
    row's, which the crate only stores when the row format comes first."""
    path = tmp_path / "dates.xlsx"
    bold = Format().set_bold()
    write_worksheet(
        _dated(kind),
        str(path),
        dedupe_strings=buffered,
        row_formats={r: bold for r in (1, 2, 3, 4, 5)},
        row_heights={2: 30, 3: 0, 5: 25},
        outline={"rows": [{"from": 1, "to": 3}, {"from": 5, "to": 5, "collapsed": True}]},
    )
    ws = openpyxl.load_workbook(path).active
    for r in range(2, 7):
        cell = ws.cell(row=r, column=1)
        assert cell.is_date and cell.font.b, (r, cell.number_format)
    dims = ws.row_dimensions
    assert dims[3].height == pytest.approx(30, abs=0.5) and not dims[3].hidden
    # A height of 0 hides the row inside an open group too.
    assert dims[4].hidden and not dims[2].hidden
    assert dims[6].hidden and dims[6].height == pytest.approx(25, abs=0.5)
    assert [dims[r].outlineLevel for r in range(2, 7)] == [1, 1, 1, 0, 1]


# A cell with a format of its own ignores its row's in Excel, so the row's
# is merged into it.
def _bottom(ws, ref):
    return ws[ref].border.bottom.style


def test_row_format_reaches_formatted_cells(tmp_path):
    border = Format().set_border_bottom("thin")
    rows = [{"a": "x", "f": 1.5, "d": datetime.date(2020, 1, 1)} for _ in range(4)]
    path = tmp_path / "rf.xlsx"
    write_worksheet(
        rows,
        str(path),
        bold_headers=True,
        banded_rows="#EEEEEE",
        float_format="0.00",
        row_formats={0: border, 2: border},
        totals_row={"f": "sum"},
        totals_format=Format().set_bold(),
        column_formats={"a": Format().set_italic()},
    )
    ws = openpyxl.load_workbook(path).active
    for ref in ("A1", "B1", "C1"):
        assert ws[ref].font.bold and _bottom(ws, ref) == "thin"
    # Row 2 (0-based) is a band row: fill, number format and border together.
    assert ws["B3"].fill.fgColor.rgb.endswith("EEEEEE")
    assert ws["B3"].number_format == "0.00" and _bottom(ws, "B3") == "thin"
    assert ws["A3"].font.italic and _bottom(ws, "A3") == "thin"
    assert _bottom(ws, "C3") == "thin"
    assert _bottom(ws, "B2") is None


def test_row_format_reaches_totals_cells(tmp_path):
    rows = [{"f": 1.0}, {"f": 2.0}]
    path = tmp_path / "rt.xlsx"
    write_worksheet(
        rows,
        str(path),
        totals_row={"f": "sum"},
        totals_format=Format().set_bold(),
        row_formats={3: Format().set_border_top("thin")},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["A4"].font.bold and ws["A4"].border.top.style == "thin"


def test_row_index_past_last_row_names_the_option():
    import io

    for option in ("row_heights", "row_formats"):
        value = 20 if option == "row_heights" else Format()
        with pytest.raises(ValueError, match=f"{option}: row 2000000 is past"):
            write_worksheet([{"a": 1}], io.BytesIO(), **{option: {2_000_000: value}})


def _cell_fills(path, cells):
    ws = openpyxl.load_workbook(path).active
    return [ws[c].fill.fgColor.rgb for c in cells]


def test_row_format_on_the_first_date_stays_on_its_row(tmp_path):
    from unittest import mock

    import pandas as pd

    red = Format().set_background_color("#FF0000")
    recs = [{"d": datetime.datetime(2024, 1, i + 1)} for i in range(4)]
    frames = [pd.DataFrame(recs).astype(object), pd.DataFrame(recs)]
    for data in [recs, *frames]:
        path = tmp_path / "rf.xlsx"
        with mock.patch.object(
            pd.DataFrame, "__arrow_c_stream__", side_effect=ImportError("no pyarrow"), create=True
        ):
            write_worksheet(data, str(path), row_formats={1: red})
        assert _cell_fills(path, ["A1", "A2", "A3", "A4"]) == [
            NO_FILL,
            "FFFF0000",
            NO_FILL,
            NO_FILL,
        ]


def test_row_format_reaches_numbers_after_dates_cells_merges_and_links(tmp_path):
    red = Format().set_background_color("#FF0000")
    path = tmp_path / "a.xlsx"
    write_worksheet([{"m": datetime.date(2024, 1, 1)}, {"m": 5}], str(path), row_formats={2: red})
    assert _cell_fills(path, ["A3"]) == ["FFFF0000"]

    path = tmp_path / "b.xlsx"
    write_worksheet(
        [{"a": 1, "b": 2}],
        str(path),
        header_row=2,
        row_formats={0: red, 1: red},
        cells={
            "C1": datetime.date(2024, 1, 1),
            "D1": {"value": "x", "format": Format().set_bold()},
        },
        merge_ranges=[(1, 0, 1, 1, "Banner", Format().set_bold())],
    )
    assert _cell_fills(path, ["C1", "D1", "A2"]) == ["FFFF0000"] * 3

    path = tmp_path / "c.xlsx"
    write_worksheet(
        [{"u": "https://example.org"}], str(path), url_columns=["u"], row_formats={1: red}
    )
    assert _cell_fills(path, ["A2"]) == ["FFFF0000"]


def test_arrow_dates_on_a_row_format_row_keep_the_column_format(tmp_path):
    import pandas as pd

    path = tmp_path / "d.xlsx"
    frame = pd.DataFrame({"d": pd.to_datetime(["2024-01-01", "2024-01-02", "2024-01-03"])})
    write_worksheet(
        frame,
        str(path),
        column_formats={"d": Format().set_num_format("dd/mm/yyyy")},
        row_formats={2: Format().set_bold()},
    )
    ws = openpyxl.load_workbook(path).active
    assert [ws[f"A{i}"].number_format for i in (2, 3, 4)] == ["dd/mm/yyyy"] * 3
    assert ws["A3"].font.b


@pytest.mark.parametrize("arrow", [False, True])
def test_links_keep_their_style_on_band_rows_and_text_stays_plain(tmp_path, arrow):
    import pandas as pd

    def data(rows):
        return pd.DataFrame(rows) if arrow else rows

    path = tmp_path / "l.xlsx"
    write_worksheet(
        data([{"u": "https://a.org"}] * 3), str(path), url_columns=["u"], banded_rows=BAND
    )
    ws = openpyxl.load_workbook(path).active
    assert [ws[f"A{i}"].font.u for i in (2, 3, 4)] == ["single"] * 3
    assert ws["A3"].fill.fgColor.rgb == BAND_ARGB

    path = tmp_path / "t.xlsx"
    write_worksheet(
        data([{"u": "not a url"}, {"u": "x"}]),
        str(path),
        url_columns=["u"],
        row_formats={1: Format().set_bold()},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["A2"].font.u is None and ws["A2"].font.b


@pytest.mark.parametrize("arrow", [False, True])
def test_formula_columns_are_banded(tmp_path, arrow):
    import pandas as pd

    rows = [{"a": 1}, {"a": 2}]
    path = tmp_path / "f.xlsx"
    write_worksheet(
        pd.DataFrame(rows) if arrow else rows,
        str(path),
        banded_rows=BAND,
        formula_columns={"t": "=A{row}*2"},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["B3"].fill.fgColor.rgb == BAND_ARGB


@pytest.mark.parametrize(
    "kwargs",
    [{"header_format": Format().set_italic()}, {"float_format": "0.00"}, {"banded_rows": BAND}, {}],
)
def test_index_columns_stay_bold(tmp_path, kwargs):
    import pandas as pd
    import polars as pl

    rows = [
        {"n": "a", "x": 1.5, "d": datetime.date(2024, 1, 1)},
        {"n": "b", "x": 2.5, "d": datetime.date(2024, 1, 2)},
    ]
    frames = [rows, pd.DataFrame(rows).astype({"d": "datetime64[s]"}), pl.DataFrame(rows)]
    for data in frames:
        path = tmp_path / "i.xlsx"
        write_worksheet(data, str(path), index_columns=["n", "x", "d"], **kwargs)
        ws = openpyxl.load_workbook(path).active
        assert all(ws[c].font.b for c in ("A2", "B2", "C2", "A3", "B3", "C3"))
        assert ws["C2"].is_date


@pytest.mark.parametrize("arrow", [False, True])
def test_an_index_date_column_keeps_bold_and_date_on_totals(tmp_path, arrow):
    import pandas as pd

    rows = [{"d": datetime.datetime(2024, 1, 1)}, {"d": datetime.datetime(2024, 1, 5)}]
    path = tmp_path / "t.xlsx"
    write_worksheet(
        pd.DataFrame(rows) if arrow else rows,
        str(path),
        index_columns=["d"],
        totals_row={"d": "max"},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["A4"].number_format == ws["A2"].number_format and ws["A4"].font.b
    assert ws["A2"].is_date and ws["A2"].font.b


def test_an_index_formula_column_stays_bold_on_band_rows(tmp_path):
    path = tmp_path / "f.xlsx"
    write_worksheet(
        [{"a": 1}, {"a": 2}, {"a": 3}],
        str(path),
        index_columns=["a", "t"],
        formula_columns={"t": "=A{row}*2"},
        banded_rows=BAND,
    )
    ws = openpyxl.load_workbook(path).active
    assert [ws[f"B{i}"].font.b for i in (2, 3, 4)] == [True] * 3


@pytest.mark.parametrize("arrow", [False, True])
def test_index_columns_with_a_table_keep_date_formats(tmp_path, arrow):
    import pandas as pd

    rows = [{"n": 1, "d": datetime.date(2020, 1, 1)}, {"n": 2, "d": datetime.date(2020, 1, 2)}]
    data = pd.DataFrame(rows).astype({"d": "datetime64[s]"}) if arrow else rows
    path = tmp_path / "t.xlsx"
    write_worksheet(data, str(path), index_columns=["d"], table=True, totals_row={"d": "max"})
    ws = openpyxl.load_workbook(path).active
    assert ws["B2"].is_date and ws["B2"].font.b
    assert ws["B4"].number_format == ws["B2"].number_format and ws["B4"].font.b


def test_totals_keep_dates_on_banded_and_index_formatted_columns(tmp_path):
    rows = [{"n": 1.5, "d": datetime.date(2020, 1, 1)}, {"n": 2.5, "d": datetime.date(2020, 1, 2)}]
    path = tmp_path / "b.xlsx"
    write_worksheet(rows, str(path), banded_rows=BAND, totals_row={"d": "max"})
    ws = openpyxl.load_workbook(path).active
    assert ws["B4"].number_format == ws["B2"].number_format

    path = tmp_path / "i.xlsx"
    write_worksheet(
        rows,
        str(path),
        index_columns=["n"],
        column_formats={"n": Format().set_num_format("0.000")},
        totals_row={"n": "sum"},
    )
    ws = openpyxl.load_workbook(path).active
    assert ws["A4"].number_format == "0.000" and ws["A4"].font.b


@pytest.mark.parametrize("rows", [[{"a": 1}], []])
@pytest.mark.parametrize("header_row", [1_048_576, 2**32 - 1])
def test_header_row_past_the_last_row_is_refused(rows, header_row, tmp_path):
    with pytest.raises(ValueError, match=rf"^header_row: {header_row} is past Excel's last row"):
        write_worksheet(rows, str(tmp_path / "h.xlsx"), header_row=header_row)


def test_header_row_past_the_last_row_names_the_sheet(tmp_path):
    with pytest.raises(ValueError, match=r"^header_row\['B'\]: 1048576 is past"):
        write_worksheets(
            [("A", [{"a": 1}]), ("B", [])], str(tmp_path / "h.xlsx"), header_row={"B": 1_048_576}
        )


def test_header_row_on_the_last_row_still_writes_an_empty_sheet(tmp_path):
    path = tmp_path / "h.xlsx"
    write_worksheet([], str(path), header_row=1_048_575)
    ws = openpyxl.load_workbook(path).active
    assert ws.max_row == 1 and ws["A1"].value is None
