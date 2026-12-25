"""``FastExcel``: buffer reuse after a failed save, where its warnings point, chartsheet input."""

import io
import warnings

import pytest

from rustpy_xlsxwriter import FastExcel

ROWS = [{"a": 1, "b": "x"}]


def test_a_failed_csv_save_into_a_buffer_cannot_be_retried():
    """The rows before the bad one are already in the buffer: a retry would append."""
    rows = [{"a": "x" * 100} for _ in range(5000)] + [{"a": 1j}]
    buf = io.BytesIO()
    excel = FastExcel(buf, output_format="csv").sheet("S", rows)
    with pytest.raises(ValueError, match="complex"):
        excel.save()
    assert buf.getvalue()
    rows.pop()
    with pytest.raises(RuntimeError, match="may have written to this buffer"):
        excel.save()


def test_an_xlsx_save_refused_by_validation_can_be_retried():
    """A bad value fails before the xlsx reaches the buffer, so the buffer is still empty."""
    rows = [{"a": 1j}]
    buf = io.BytesIO()
    excel = FastExcel(buf).sheet("S", rows)
    with pytest.raises(ValueError):
        excel.save()
    assert buf.getvalue() == b""
    rows[0] = {"a": 1}
    excel.save()
    assert buf.getvalue()


def _caught(action):
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        action()
    return caught


def test_warnings_from_the_with_block_exit_point_at_the_user():
    def action():
        with FastExcel(io.BytesIO(), output_format="csv") as excel:
            excel.format(bold_headers=True).sheet("S", ROWS)

    caught = _caught(action)
    assert [w.filename for w in caught] == [__file__]


def test_writer_warnings_through_save_point_at_the_user():
    caught = _caught(
        lambda: (
            FastExcel(io.BytesIO())
            .format(index_columns=["zz"])
            .sheet("S", ROWS, conditional_formats={"nope": {"type": "duplicate"}})
            .save()
        )
    )
    assert len(caught) == 2
    assert {w.filename for w in caught} == {__file__}
    assert {w.category for w in caught} == {UserWarning}


def test_writer_warnings_reach_the_user_when_the_write_fails():
    def action():
        excel = FastExcel(io.BytesIO()).sheet("A", ROWS, column_widths={"zz": 3})
        with pytest.raises(ValueError):
            excel.sheet("B", [{"a": 1j}]).save()

    caught = _caught(action)
    expected = "column_widths on sheet 'A': unknown column 'zz', skipped"
    assert [str(w.message) for w in caught] == [expected]
    assert caught[0].filename == __file__


def test_a_warning_turned_into_an_error_still_aborts_the_write():
    buf = io.BytesIO()
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        with pytest.raises(UserWarning, match="index_columns"):
            FastExcel(buf).format(index_columns=["zz"]).sheet("S", ROWS).save()
    assert buf.getvalue() == b""


def test_a_chartsheet_chart_that_is_not_a_dict_is_a_type_error():
    with pytest.raises(TypeError, match="chartsheet 'C': chart must be a dict, not list"):
        FastExcel(io.BytesIO()).chartsheet("C", "S", [])
