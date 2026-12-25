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


def test_xlsx_still_holds_the_widened_float32(tmp_path):
    pa = pytest.importorskip("pyarrow")
    openpyxl = pytest.importorskip("openpyxl")
    path = tmp_path / "out.xlsx"
    write_worksheet(pa.table({"f": pa.array([0.1], pa.float32())}), str(path))
    assert openpyxl.load_workbook(path).active.cell(2, 1).value == 0.10000000149011612
