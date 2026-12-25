"""Round-3 fixes: buffer retry after a failed write, the quiet extension flag,
a chartsheet-only with-block, and what the timezone helpers let through."""

import io

import pytest

import rustpy_xlsxwriter
from rustpy_xlsxwriter import FastExcel, _timezones

ROWS = [{"a": 1, "b": "x"}]


class _FailsPartWay(io.RawIOBase):
    """Takes the first 1000 bytes it is given, then fails like a full disk."""

    def __init__(self):
        self.data = bytearray()
        self.calls = 0

    def writable(self):
        return True

    def write(self, b):
        self.calls += 1
        if self.calls > 1:
            raise OSError("disk full")
        taken = bytes(b)[:1000]
        self.data += taken
        return len(taken)


def test_an_xlsx_save_whose_target_write_failed_cannot_be_retried():
    """The target already holds part of the file: a retry would append a second copy."""
    target = _FailsPartWay()
    excel = FastExcel(target).sheet("S", ROWS)
    with pytest.raises(OSError, match="disk full"):
        excel.save()
    assert len(target.data) == 1000
    with pytest.raises(RuntimeError, match="may have written to this buffer"):
        excel.save()


def test_an_oserror_writing_to_a_path_still_allows_a_retry(tmp_path):
    excel = FastExcel(tmp_path / "missing" / "out.xlsx").sheet("S", ROWS)
    with pytest.raises(OSError):
        excel.save()
    (tmp_path / "missing").mkdir()
    excel.save()
    assert (tmp_path / "missing" / "out.xlsx").stat().st_size > 0


@pytest.mark.filterwarnings("ignore:write_worksheets")
def test_the_quiet_extension_flag_is_reset_after_the_save(tmp_path):
    flag = rustpy_xlsxwriter._quiet_extension
    FastExcel(tmp_path / "out.csv", output_format="xlsx").sheet("S", ROWS).save()
    assert flag.get() is False
    with pytest.raises(ValueError):
        FastExcel(tmp_path / "bad.csv", output_format="xlsx").sheet("S", [{"a": 1j}]).save()
    assert flag.get() is False


def test_write_worksheets_still_warns_about_a_csv_path(tmp_path):
    """Only FastExcel's explicit output_format silences it."""
    with pytest.warns(UserWarning, match="always writes an xlsx"):
        rustpy_xlsxwriter.write_worksheets([("S", ROWS)], tmp_path / "out.csv")


def test_a_with_block_holding_only_a_chartsheet_raises_like_save():
    with pytest.raises(ValueError, match="No sheets added"):
        with FastExcel(io.BytesIO()) as excel:
            excel.chartsheet("C", "S", {"type": "line", "series": ["a"]})


def test_an_empty_with_block_still_exits_quietly():
    with FastExcel(io.BytesIO()):
        pass


class _Raises:
    """Stands in for a polars frame, series and namespace; any use raises ``exc``."""

    def __init__(self, exc, dtype=None):
        self.exc = exc
        self.columns = ["d"]
        self.dtypes = [dtype]

    def get_column(self, name):
        raise self.exc

    def to_series(self, i):
        return self

    def alias(self, name):
        return self

    @property
    def dt(self):
        raise self.exc


@pytest.mark.parametrize("exc", [MemoryError(), KeyboardInterrupt(), SystemExit(), GeneratorExit()])
def test_the_polars_helpers_let_fatal_errors_through(exc):
    pl = pytest.importorskip("polars")
    with pytest.raises(type(exc)):
        _timezones._polars(_Raises(exc), [0])
    with pytest.raises(type(exc)):
        _timezones.refuse_polars_far_years(_Raises(exc, pl.Date), [0])


def test_the_polars_helpers_still_turn_a_panic_into_a_value_error():
    pl = pytest.importorskip("polars")
    panic = pl.exceptions.PanicException("boom")
    with pytest.raises(ValueError, match="local time cannot be worked out"):
        _timezones._polars(_Raises(panic), [0])
    with pytest.raises(ValueError, match="outside the years 1 to 9999"):
        _timezones.refuse_polars_far_years(_Raises(panic, pl.Date), [0])
