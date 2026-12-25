"""What `write_csv` refuses up front, and 32-bit floats written as such."""

import io

import pytest

from rustpy_xlsxwriter import write_csv, write_worksheet


def _csv(data, **kwargs):
    buf = io.BytesIO()
    write_csv(data, buf, **kwargs)
    return buf.getvalue().decode().splitlines()


def test_a_dict_is_not_a_list_of_rows():
    with pytest.raises(TypeError, match=r"^records: a dict is not a list of rows: wrap one row"):
        write_csv({"a": 1}, io.BytesIO())


@pytest.mark.parametrize("data", ["a,b", b"a,b"], ids=["str", "bytes"])
def test_text_is_not_a_list_of_rows(data):
    with pytest.raises(TypeError, match=r"^records: a str or bytes is not a list of rows"):
        write_csv(data, io.BytesIO())


def test_a_text_mode_target_is_named(tmp_path):
    with pytest.raises(TypeError, match=r"^file_name: .*binary mode \('wb'\)"):
        write_csv([{"a": 1}], io.StringIO())
    with open(tmp_path / "out.csv", "w") as f, pytest.raises(TypeError, match="binary mode"):
        write_csv([{"a": 1}], f)


@pytest.mark.parametrize(
    "make",
    [
        lambda: [{"a": 1}],
        lambda: pytest.importorskip("pandas").DataFrame({"a": [1]}),
        lambda: pytest.importorskip("polars").DataFrame({"a": [1]}),
    ],
    ids=["records", "pandas", "polars"],
)
def test_an_empty_columns_list_is_refused(make):
    with pytest.raises(ValueError, match=r"^columns: the list is empty"):
        write_csv(make(), io.BytesIO(), columns=[])


@pytest.mark.parametrize(
    "make",
    [
        lambda: [{}],
        lambda: pytest.importorskip("pandas").DataFrame(index=range(3)),
        lambda: pytest.importorskip("pyarrow").table({"a": [1]}).select([]),
    ],
    ids=["records", "pandas", "pyarrow"],
)
def test_data_with_no_columns_is_refused(make):
    with pytest.raises(ValueError, match=r"^the data has no columns"):
        write_csv(make(), io.BytesIO())


def test_an_empty_list_is_still_an_empty_file():
    assert _csv([]) == []


def test_float32_keeps_its_short_text():
    pa = pytest.importorskip("pyarrow")
    np = pytest.importorskip("numpy")
    table = pa.table({"f": pa.array([0.1, 1.1], pa.float32()), "d": [0.1, 1.1]})
    assert _csv(table) == ["f,d", "0.1,0.1", "1.1,1.1"]
    half = pa.table({"h": pa.array(np.array([1.5, -2.25], np.float16))})
    assert _csv(half) == ["h", "1.5", "-2.25"]


def test_float32_fallback_matches_the_arrow_path():
    pd = pytest.importorskip("pandas")
    pl = pytest.importorskip("polars")
    np = pytest.importorskip("numpy")

    class PdNoArrow(pd.DataFrame):
        def __arrow_c_stream__(self, *args, **kwargs):
            raise RuntimeError("forced fallback")

    class PlNoArrow(pl.DataFrame):
        def __arrow_c_stream__(self, *args, **kwargs):
            raise RuntimeError("forced fallback")

    data = {
        "np": np.array([0.1], np.float32),
        "nullable": pd.array([0.1], dtype="Float32"),
        "wide": [0.1],
    }
    assert _csv(PdNoArrow(data)) == ["np,nullable,wide", "0.1,0.1,0.1"]
    frame = pl.DataFrame({"f": [0.1]}, schema={"f": pl.Float32})
    frame.__class__ = PlNoArrow
    assert _csv(frame) == ["f", "0.1"]


def test_xlsx_holds_the_short_float32_and_float16(tmp_path):
    pa = pytest.importorskip("pyarrow")
    np = pytest.importorskip("numpy")
    openpyxl = pytest.importorskip("openpyxl")
    path = tmp_path / "out.xlsx"
    table = pa.table(
        {
            "f": pa.array([0.1], pa.float32()),
            "h": pa.array(np.array([0.1], np.float16)),
        }
    )
    write_worksheet(table, str(path))
    assert [c.value for c in openpyxl.load_workbook(path).active[2]] == [0.1, 0.1]


def test_float16_keeps_its_own_short_text():
    pa = pytest.importorskip("pyarrow")
    np = pytest.importorskip("numpy")
    values = np.array([0.1, 0.2, 65504, 6e-8], np.float16)
    assert _csv(pa.table({"h": pa.array(values)})) == ["h", "0.1", "0.2", "65500.0", "6e-8"]


def test_numpy_float32_and_float16_scalars_keep_their_short_text():
    np = pytest.importorskip("numpy")
    pd = pytest.importorskip("pandas")
    row = {"f": np.float32(0.1), "h": np.float16(0.1), "d": np.float64(0.1)}
    assert _csv([row, row]) == ["f,h,d", "0.1,0.1,0.1", "0.1,0.1,0.1"]
    mixed = pd.DataFrame({"o": pd.Series([np.float32(0.1), np.float16(0.2), "x"], dtype=object)})
    assert _csv(mixed) == ["o", "0.1", "0.2", "x"]


class _Short(io.RawIOBase):
    """A raw file that takes half of each write and says so."""

    def __init__(self):
        self.buf = bytearray()

    def writable(self):
        return True

    def write(self, data):
        taken = bytes(data[: max(1, len(data) // 2)])
        self.buf += taken
        return len(taken)


@pytest.mark.parametrize(
    "make",
    [
        lambda rows: rows,
        lambda rows: pytest.importorskip("pandas").DataFrame(rows),
        lambda rows: pytest.importorskip("polars").DataFrame(rows),
    ],
    ids=["records", "pandas", "polars"],
)
def test_a_writer_that_takes_part_of_each_write_gets_all_of_it(make):
    rows = [{"a": i, "s": "x" * 10} for i in range(20000)]
    target = _Short()
    write_csv(make(rows), target)
    expected = _csv(rows)
    assert bytes(target.buf).decode().splitlines() == expected


def test_empty_records_with_columns_write_the_header():
    assert _csv([], columns=["a", "b"]) == ["a,b"]
    assert _csv(iter([]), columns=["a"]) == ["a"]
    assert _csv([], columns=["a"], header=False) == []
    with pytest.raises(ValueError, match=r"^columns: the list is empty"):
        _csv([], columns=[])
    with pytest.raises(ValueError, match=r"^columns: 'a' is listed more than once"):
        _csv([], columns=["a", "a"])


@pytest.mark.parametrize(
    "value, what",
    [([1], "a list"), ((1,), "a tuple"), ({"x": 1}, "a dict"), ({1}, "a set")],
)
def test_a_container_in_a_record_is_refused(value, what):
    with pytest.raises(ValueError, match=rf"^record 1, key 'v': .*{what}"):
        _csv([{"v": 1}, {"v": value}])
    with pytest.raises(ValueError, match=rf"^record 0, key 'v': .*{what}"):
        _csv([{"v": value}])


def test_an_array_in_a_record_is_refused():
    np = pytest.importorskip("numpy")
    with pytest.raises(ValueError, match=r"^record 0, key 'v': .*an array"):
        _csv([{"v": np.array([1, 2])}])
