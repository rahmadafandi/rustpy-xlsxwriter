"""CSV writer: Ctrl-C, record errors, Arrow arrays, raw writers and option checks."""

import io
import os
import signal
import threading

import numpy as np
import pyarrow as pa
import pytest

from rustpy_xlsxwriter import write_csv, write_worksheet


def _interrupted(data, path):
    timer = threading.Timer(0.05, os.kill, (os.getpid(), signal.SIGINT))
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
