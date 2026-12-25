"""CSV writer: Ctrl-C, record errors, Arrow arrays, raw writers and option checks."""

import _thread
import io
import os
import threading

import numpy as np
import pyarrow as pa
import pytest

from rustpy_xlsxwriter import write_csv, write_worksheet


def _interrupted(data, path):
    # Portable Ctrl-C: os.kill(pid, SIGINT) ends the process on Windows.
    timer = threading.Timer(0.05, _thread.interrupt_main)
    timer.start()
    try:
        with pytest.raises(KeyboardInterrupt):
            write_csv(data, path)
    finally:
        timer.cancel()


def test_ctrl_c_stops_a_records_write_and_keeps_the_old_file(tmp_path):
    path = tmp_path / "out.csv"
    path.write_text("old")
    _interrupted([{"a": float(i), "b": i} for i in range(1_000_000)], path)
    assert path.read_text() == "old"
    assert os.listdir(tmp_path) == ["out.csv"]


def test_ctrl_c_stops_a_detached_arrow_write(tmp_path):
    path = tmp_path / "out.csv"
    path.write_text("old")
    _interrupted(pa.table({"a": np.arange(3_000_000, dtype=np.float64)}), path)
    assert path.read_text() == "old"
    assert os.listdir(tmp_path) == ["out.csv"]


@pytest.mark.parametrize("write", [write_csv, write_worksheet])
@pytest.mark.parametrize(
    ("records", "message"),
    [
        ([{"a": 1}, 5], "record 1: items in records must be dictionaries, not int"),
        ([{1: 2}], "record 0: keys must be strings, not 1"),
        ([{"a": 1}, {"a": 2, 3: 4}], "record 1: keys must be strings, not 3"),
    ],
)
def test_record_errors_match_xlsx(write, records, message):
    with pytest.raises(TypeError, match=f"^{message}$"):
        write(records, io.BytesIO())


def test_record_resized_while_written():
    record = {"a": None, "b": 2}

    class Shrinks:
        def __str__(self):
            record.pop("b", None)
            return "v"

    record["a"] = Shrinks()
    with pytest.raises(RuntimeError, match="^record 1: the dict changed size"):
        write_csv([{"a": 1, "b": 2}, record], io.BytesIO())


@pytest.mark.parametrize("write", [write_csv, write_worksheet])
def test_chunked_array_is_refused(write):
    with pytest.raises(TypeError, match="is one column; pass a pyarrow Table or RecordBatch"):
        write(pa.chunked_array([[1, 2]]), io.BytesIO())


def test_array_is_refused():
    with pytest.raises(
        TypeError,
        match="^records: a pyarrow Array is one column; pass a pyarrow Table or RecordBatch$",
    ):
        write_csv(pa.array([1, 2]), io.BytesIO())


def _failing_stream(exc):
    schema = pa.schema([("a", pa.int64())])

    def batches():
        yield pa.record_batch([pa.array([1, 2])], schema=schema)
        raise exc

    return pa.RecordBatchReader.from_batches(schema, batches())


@pytest.mark.parametrize(
    ("exc", "kind"),
    [
        (KeyboardInterrupt("stop"), KeyboardInterrupt),
        (SystemExit(3), SystemExit),
        (SystemExit, SystemExit),
        (ValueError("KeyboardInterrupt"), RuntimeError),
    ],
)
def test_producer_interrupts_keep_their_type(exc, kind):
    with pytest.raises(BaseException) as info:
        write_csv(_failing_stream(exc), io.BytesIO())
    assert info.type is kind


class _Raw(io.RawIOBase):
    def __init__(self, reply):
        self.reply = reply
        self.buf = bytearray()
        self.calls = 0

    def writable(self):
        return True

    def write(self, b):
        self.calls += 1
        return self.reply(self, b)


ROWS = [{"a": "x" * 100, "b": i} for i in range(3000)]


def test_raw_writer_counting_too_many_bytes():
    def over(w, b):
        w.buf += bytes(b)
        return len(b) + 5

    with pytest.raises(OSError, match="more than the"):
        write_csv(ROWS, _Raw(over))


def test_raw_writer_returning_a_bool():
    with pytest.raises(OSError, match="returned True, which is not a byte count"):
        write_csv([{"a": "xy"}], _Raw(lambda w, b: True))


def test_raw_writer_blocking_reports_bytes_written():
    def blocks(w, b):
        if w.calls < 3:
            w.buf += bytes(b[:10])
            return 10
        return None

    with pytest.raises(BlockingIOError) as info:
        write_csv(ROWS, _Raw(blocks))
    assert info.value.characters_written == 20


def test_raw_writer_short_writes_get_every_byte():
    def short(w, b):
        w.buf += bytes(b[:1000])
        return min(len(b), 1000)

    w = _Raw(short)
    write_csv(ROWS, w)
    ref = io.BytesIO()
    write_csv(ROWS, ref)
    assert bytes(w.buf) == ref.getvalue()


def test_compression_level_refuses_numpy_bool():
    with pytest.raises(ValueError, match="not the bool True"):
        write_worksheet([{"a": 1}], io.BytesIO(), compression_level=np.True_)


def test_columns_as_str_is_refused():
    with pytest.raises(TypeError, match="^columns: a list of column names, not a str$"):
        write_csv([{"a": 1}], io.BytesIO(), columns="a")
