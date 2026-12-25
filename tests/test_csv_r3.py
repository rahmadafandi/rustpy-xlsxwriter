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
