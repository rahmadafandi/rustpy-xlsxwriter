"""`write_csv` to a path streams instead of holding the file in memory.

It used to build the whole output in one buffer and write it at the end,
so peak memory grew by exactly the size of the file. A path or a file-like
target now receives the output in chunks as the rows are produced.

Streaming means part of the file can reach disk before an error is found,
and two things rewind output: a record that misses the pointer fast path,
and the Arrow path, which on failure starts over on the per-object path.
Each test that needs it writes well past the 64 KiB chunk, so the rewind
happens after earlier chunks are already on disk.
"""

import io
import os
import subprocess
import sys
import textwrap

import pytest

from rustpy_xlsxwriter import write_csv, write_worksheet

ROWS = 20_000  # about 600 KB of CSV: several chunks


def _records(n=ROWS):
    return [{"id": i, "name": f"customer {i}", "score": i * 0.5} for i in range(n)]


def _to_bytes(data, **kwargs):
    buf = io.BytesIO()
    write_csv(data, buf, **kwargs)
    return buf.getvalue()


@pytest.mark.parametrize("bom", [False, True])
def test_path_output_matches_the_buffer_output(tmp_path, bom):
    path = tmp_path / "out.csv"
    write_csv(_records(), str(path), bom=bom)
    data = path.read_bytes()
    assert len(data) > 4 * 64 * 1024
    assert data == _to_bytes(_records(), bom=bom)


def test_reordered_records_rewind_within_a_chunk(tmp_path):
    """A reordered record misses the pointer fast path and is rewound and
    written again by name. That must still work in the middle of a stream."""
    records = _records()
    for i in range(1, ROWS, 997):
        records[i] = {"score": records[i]["score"], "name": records[i]["name"], "id": i}
    path = tmp_path / "out.csv"
    write_csv(records, path)
    assert path.read_bytes() == _to_bytes(_records())


def test_polars_frame_streams_through_the_arrow_path(tmp_path):
    pl = pytest.importorskip("polars")
    df = pl.DataFrame(_records())
    path = tmp_path / "out.csv"
    write_csv(df, path)
    assert path.read_bytes() == _to_bytes(df)
    assert path.read_bytes() == _to_bytes(_records())


class _FailingArrowFrame:
    """A pandas frame whose Arrow stream breaks after some batches.

    The writer then starts over on the per-column path. By then several chunks
    of Arrow output are on disk, and the restart has to clear them."""

    def __init__(self, df, good_batches):
        self._df = df
        self._good = good_batches
        self.columns = df.columns
        self.dtypes = df.dtypes
        self.iloc = df.iloc

    def __len__(self):
        return len(self._df)

    def __arrow_c_stream__(self, requested_schema=None):
        import pyarrow as pa

        table = pa.Table.from_pandas(self._df, preserve_index=False)
        batches = table.to_batches(max_chunksize=1000)

        def gen():
            yield from batches[: self._good]
            raise RuntimeError("stream broke")

        reader = pa.RecordBatchReader.from_batches(table.schema, gen())
        return reader.__arrow_c_stream__(requested_schema)


@pytest.mark.parametrize("bom", [False, True])
def test_arrow_failure_before_the_first_batch_is_retried(tmp_path, bom):
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    path = tmp_path / "out.csv"
    write_csv(_FailingArrowFrame(pd.DataFrame(_records()), good_batches=0), path, bom=bom)
    assert path.read_bytes() == _to_bytes(_records(), bom=bom)


def test_arrow_failure_after_the_first_batch_is_not_retried(tmp_path):
    """The native exports fail, if at all, before the first batch, so a later
    failure is the producer's own, and a retry would rewrite the file."""
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    path = tmp_path / "out.csv"
    path.write_bytes(b"old")
    with pytest.raises(RuntimeError, match="stream broke"):
        write_csv(_FailingArrowFrame(pd.DataFrame(_records()), good_batches=10), path)
    assert path.read_bytes() == b"old"
    assert os.listdir(tmp_path) == ["out.csv"]


@pytest.mark.parametrize("exc", [KeyboardInterrupt, MemoryError])
@pytest.mark.parametrize("good", [0, 1])
def test_an_arrow_producer_interrupt_keeps_its_type(exc, good):
    pa = pytest.importorskip("pyarrow")
    table = pa.table({"a": list(range(10))})

    class Stream:
        def __arrow_c_stream__(self, requested_schema=None):
            def gen():
                yield from table.to_batches(max_chunksize=2)[:good]
                raise exc

            reader = pa.RecordBatchReader.from_batches(table.schema, gen())
            return reader.__arrow_c_stream__(requested_schema)

    with pytest.raises(exc, match="Failed to read Arrow batch"):
        write_csv(Stream(), io.BytesIO())
    with pytest.raises(exc, match="Failed to read Arrow batch"):
        write_worksheet(Stream(), io.BytesIO())


@pytest.mark.skipif(not hasattr(os, "mkfifo"), reason="needs a FIFO")
def test_arrow_failure_after_rows_reached_a_fifo_is_not_retried(tmp_path):
    """Rows already read from a FIFO cannot be taken back, so the retry
    would only send them twice, and its rewind hid the real error behind
    EINVAL."""
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    fifo = tmp_path / "pipe.csv"
    os.mkfifo(fifo)
    # A reader in another process: the write holds the GIL, so a thread
    # here could not drain the pipe.
    out = tmp_path / "got.csv"
    with open(out, "wb") as sink:
        reader = subprocess.Popen(["cat", str(fifo)], stdout=sink)
        with pytest.raises(RuntimeError, match="stream broke"):
            write_csv(_FailingArrowFrame(pd.DataFrame(_records()), good_batches=10), str(fifo))
        reader.wait(timeout=10)
    assert out.read_bytes().count(b"id,name,score") == 1


class _ExportRaises:
    """A frame whose Arrow export itself raises `exc`."""

    columns = ["a"]

    def __init__(self, exc):
        self._exc = exc

    def __arrow_c_stream__(self, requested_schema=None):
        raise self._exc

    @property
    def iloc(self):  # pragma: no cover - must not be reached
        raise AssertionError("retried on the slow path")


@pytest.mark.parametrize("exc", [KeyboardInterrupt, MemoryError, OSError])
def test_an_export_interrupted_or_out_of_memory_is_not_retried(exc):
    """Only an ordinary failure of the export sends the write to the slower
    path. Ctrl-C, MemoryError and an I/O error propagate as raised."""
    with pytest.raises(exc):
        write_csv(_ExportRaises(exc("export")), io.BytesIO())


class _StreamRaises:
    """An Arrow producer that is not a DataFrame, so nothing retries it."""

    def __init__(self, exc):
        self._exc = exc

    def __arrow_c_stream__(self, requested_schema=None):
        raise self._exc


@pytest.mark.parametrize("exc", [ValueError, TypeError, ImportError, KeyError])
def test_a_stream_export_error_reaches_the_caller_unchanged(exc):
    """It was wrapped in RuntimeError for a retry that only a DataFrame gets;
    xlsx raised the original all along."""
    with pytest.raises(exc) as raised:
        write_csv(_StreamRaises(exc("boom")), io.BytesIO())
    assert type(raised.value) is exc


def test_error_after_several_chunks_leaves_no_file(tmp_path):
    """A truncated CSV reads as a complete one with fewer rows, so a write
    that fails part-way removes what it wrote."""
    records = _records()
    records.append({"id": 0, "unexpected": 1})
    path = tmp_path / "out.csv"
    with pytest.raises(ValueError, match="no column 'unexpected'"):
        write_csv(records, path)
    assert not path.exists()


def test_error_before_the_first_chunk_leaves_an_existing_file_alone(tmp_path):
    """The file is opened at the first chunk, so a write that fails before
    then never touches what was at the path, as before streaming."""
    path = tmp_path / "out.csv"
    path.write_text("previous export\n")
    with pytest.raises(ValueError):
        write_csv([{"a": 1}, {"b": 2}], path)
    assert path.read_text() == "previous export\n"


def test_error_after_the_first_chunk_leaves_an_existing_file_alone(tmp_path):
    """The rows go to a sibling temporary file, so the old export survives
    however far the write got before failing.

    This used to assert the opposite: streaming wrote straight to the target,
    so a failure past the first chunk deleted a file the caller never asked to
    replace, while the same mistake one row earlier left it untouched.
    """
    path = tmp_path / "out.csv"
    path.write_text("previous export\n")
    records = _records() + [{"id": 0, "unexpected": 1}]
    with pytest.raises(ValueError):
        write_csv(records, path)
    assert path.read_text() == "previous export\n"


def test_no_temporary_file_is_left_behind(tmp_path):
    path = tmp_path / "out.csv"
    path.write_text("previous export\n")
    records = _records() + [{"id": 0, "unexpected": 1}]
    with pytest.raises(ValueError):
        write_csv(records, path)
    assert [p.name for p in tmp_path.iterdir()] == ["out.csv"]


class _Recorder:
    def __init__(self):
        self.calls = []

    def write(self, data):
        self.calls.append(data)


def test_file_like_target_gets_chunks():
    rec = _Recorder()
    write_csv(_records(), rec)
    assert len(rec.calls) > 4
    assert max(map(len, rec.calls)) < 64 * 1024 + 4096
    assert b"".join(rec.calls) == _to_bytes(_records())


def test_a_small_file_is_one_write():
    rec = _Recorder()
    write_csv(_records(10), rec)
    assert rec.calls == [_to_bytes(_records(10))]


def test_arrow_failure_after_a_file_object_took_rows_is_not_retried():
    """Bytes handed to a file object cannot be taken back, so a retry would
    write the rows twice."""
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    rec = _Recorder()
    with pytest.raises(RuntimeError, match="stream broke"):
        write_csv(_FailingArrowFrame(pd.DataFrame(_records()), good_batches=10), rec)
    assert b"".join(rec.calls).startswith(b"id,name,score\n0,customer 0,0.0\n")


def test_arrow_failure_before_a_file_object_took_rows_is_retried():
    pd = pytest.importorskip("pandas")
    pytest.importorskip("pyarrow")
    rec = _Recorder()
    write_csv(_FailingArrowFrame(pd.DataFrame(_records(50)), good_batches=0), rec)
    assert b"".join(rec.calls) == _to_bytes(_records(50))


def test_bad_target_is_refused_before_any_row_is_written():
    calls = []

    def records():
        calls.append(1)
        yield {"a": 1}

    with pytest.raises(TypeError, match="path .* or a file-like object"):
        write_csv(records(), 42)
    assert calls == []


def test_missing_directory_is_an_oserror(tmp_path):
    with pytest.raises(OSError, match="Failed to write file"):
        write_csv(_records(10), tmp_path / "missing" / "out.csv")


@pytest.mark.skipif(os.name != "posix", reason="needs the resource module")
def test_peak_memory_does_not_grow_with_the_file(tmp_path):
    """Measured in a fresh process: before streaming, peak RSS grew by the
    size of the file (about 31 MB for this one)."""
    script = textwrap.dedent(
        """
        import os, resource, sys
        from rustpy_xlsxwriter import write_csv
        rows = [{"id": i, "name": f"customer name {i}", "score": i * 0.25,
                 "city": "Jakarta", "ok": True} for i in range(400_000)]
        before = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        write_csv(rows, sys.argv[1])
        after = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        print((after - before) * 1024, os.path.getsize(sys.argv[1]))
        """
    )
    path = tmp_path / "big.csv"
    out = subprocess.run(
        [sys.executable, "-c", script, str(path)], capture_output=True, text=True, check=True
    )
    growth, size = map(int, out.stdout.split())
    assert size > 15_000_000
    assert growth < size / 4, f"peak RSS grew {growth} bytes for a {size}-byte file"


def test_a_failing_arrow_reader_is_not_retried(tmp_path):
    """A reader cannot be read again. The retry used to find it used up and
    replace the file with an empty one, reporting success."""
    pa = pytest.importorskip("pyarrow")
    table = pa.table({"a": list(range(1000))})

    def gen():
        yield from table.to_batches()
        raise ValueError("db connection lost")

    path = tmp_path / "out.csv"
    path.write_text("OLD")
    reader = pa.RecordBatchReader.from_batches(table.schema, gen())
    with pytest.raises(Exception, match="db connection lost"):
        write_csv(reader, path)
    assert path.read_text() == "OLD"


@pytest.mark.parametrize("lib", ["pandas", "polars"])
def test_the_fallback_streams_in_blocks_of_rows(tmp_path, lib):
    """It used to read each column as one Python list, so the whole frame was
    held as Python objects. A mixed column forces it here."""
    mod = pytest.importorskip(lib)
    n = 150_000
    if lib == "pandas":
        frame = mod.DataFrame({"f": [i * 0.5 for i in range(n)], "m": [1, "x"] * (n // 2)})
    else:
        frame = _NoArrow(
            mod.DataFrame({"f": [i * 0.5 for i in range(n)], "m": ["1", "x"] * (n // 2)})
        )
    path = tmp_path / "out.csv"
    write_csv(frame, path)
    lines = path.read_text().splitlines()
    assert lines[:3] == ["f,m", "0.0,1", "0.5,x"]
    assert len(lines) == n + 1
    assert lines[65_536 + 1] == "32768.0,1" and lines[-1] == f"{(n - 1) * 0.5},x"

    import tracemalloc

    tracemalloc.start()
    write_csv(frame, path)
    _, peak = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    # One column of 150k floats as a list is about 4.8 MB.
    assert peak < 4_000_000, peak


class _NoArrow:
    """A polars frame whose Arrow export fails, as on the fallback."""

    def __init__(self, df):
        self._df = df
        self.columns = df.columns
        self.dtypes = df.dtypes

    def __len__(self):
        return len(self._df)

    def __getattr__(self, name):
        return getattr(self._df, name)

    def __arrow_c_stream__(self, requested_schema=None):
        raise RuntimeError("no Arrow")
