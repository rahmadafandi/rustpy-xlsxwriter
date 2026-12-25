import io

import openpyxl
import pytest
from conftest import XLSX_MAGIC

from rustpy_xlsxwriter import FastExcel


class TestBytesIOSingleSheet:
    def test_roundtrip(self):
        buf = io.BytesIO()
        FastExcel(buf).sheet("Sheet1", [{"Name": "Alice", "Age": 30}]).save()

        buf.seek(0)
        assert buf.read(4) == XLSX_MAGIC

        buf.seek(0)
        wb = openpyxl.load_workbook(buf)
        ws = wb.active
        assert ws.cell(1, 1).value == "Name"
        assert ws.cell(2, 1).value == "Alice"
        assert ws.cell(2, 2).value == 30
        wb.close()


class TestBytesIOMultiSheet:
    def test_roundtrip(self):
        buf = io.BytesIO()
        (
            FastExcel(buf)
            .sheet("Users", [{"Name": "Alice"}])
            .sheet("Items", [{"Item": "Laptop"}])
            .save()
        )

        buf.seek(0)
        wb = openpyxl.load_workbook(buf)
        assert wb.sheetnames == ["Users", "Items"]
        assert wb["Users"].cell(2, 1).value == "Alice"
        assert wb["Items"].cell(2, 1).value == "Laptop"
        wb.close()


class TestBytesIOErrors:
    def test_invalid_target_raises(self):
        with pytest.raises(TypeError):
            FastExcel(12345).sheet("Sheet1", [{"a": 1}]).save()


class _Short(io.RawIOBase):
    """A raw file that takes at most `limit` bytes a call and says so."""

    def __init__(self, limit=1000):
        self.buf, self.limit = bytearray(), limit

    def writable(self):
        return True

    def write(self, data):
        taken = bytes(data[: self.limit])
        self.buf += taken
        return len(taken)


class _RawShort(io.RawIOBase):
    def __init__(self):
        self.buf = bytearray()

    def writable(self):
        return True

    def write(self, data):
        taken = bytes(data[: max(1, len(data) // 3)])
        self.buf += taken
        return len(taken)


class TestShortWrites:
    @pytest.mark.parametrize("writer", [_Short, _RawShort])
    def test_xlsx_reaches_a_writer_that_takes_part_of_each_write(self, writer):
        target = writer()
        FastExcel(target).sheet("S", [{"a": i} for i in range(200)]).save()
        wb = openpyxl.load_workbook(io.BytesIO(bytes(target.buf)))
        assert wb.active.cell(201, 1).value == 199

    def test_a_writer_that_takes_nothing_is_an_error(self):
        target = _Short(limit=0)
        with pytest.raises(OSError, match=r"^file_name: the target's write\(\) took none"):
            FastExcel(target).sheet("S", [{"a": 1}]).save()

    def test_xlsx_into_a_text_mode_target_is_named(self, tmp_path):
        with pytest.raises(TypeError, match=r"^file_name: .*binary mode \('wb'\)"):
            FastExcel(io.StringIO()).sheet("S", [{"a": 1}]).save()
        with open(tmp_path / "out.xlsx", "w") as f, pytest.raises(TypeError, match="binary mode"):
            FastExcel(f).sheet("S", [{"a": 1}]).save()
