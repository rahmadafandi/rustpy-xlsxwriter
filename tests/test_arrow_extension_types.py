"""Arrow extension types reach the writer as their storage type.

A pandas ``Period`` column crosses the Arrow C stream as the extension type
``pandas.period`` over int64 storage, the count of periods since 1970. The
writer saw only the int64 and wrote ``672`` for January 2026. An extension's
storage is an encoding, not the value, so any extension the writer does not
know is refused, naming the column.
"""

import io

import openpyxl
import pytest

from rustpy_xlsxwriter import write_csv, write_worksheet

pd = pytest.importorskip("pandas")
pa = pytest.importorskip("pyarrow")

PERIODS = pd.DataFrame(
    {"month": pd.period_range("2026-01", periods=2, freq="M"), "n": [1, 2]}
)


def _xlsx(df, **kwargs):
    buf = io.BytesIO()
    write_worksheet(df, buf, **kwargs)
    buf.seek(0)
    return [[c.value for c in row] for row in openpyxl.load_workbook(buf).active.iter_rows()]


def _csv(df, **kwargs):
    buf = io.BytesIO()
    write_csv(df, buf, **kwargs)
    return buf.getvalue().decode().splitlines()


@pytest.mark.parametrize("write", [_xlsx, _csv], ids=["xlsx", "csv"])
def test_a_period_column_is_refused(write):
    with pytest.raises(ValueError) as info:
        write(PERIODS)
    message = str(info.value)
    assert "'month'" in message
    assert "pandas.period" in message
    assert "to_timestamp" in message


@pytest.mark.parametrize("write", [_xlsx, _csv], ids=["xlsx", "csv"])
def test_nothing_is_written_before_the_refusal(tmp_path, write):
    target = tmp_path / ("out.xlsx" if write is _xlsx else "out.csv")
    writer = write_worksheet if write is _xlsx else write_csv
    with pytest.raises(ValueError):
        writer(PERIODS, str(target))
    assert not target.exists()


def test_an_unselected_period_column_does_not_matter():
    assert _csv(PERIODS, columns=["n"]) == ["n", "1", "2"]


def test_the_advised_conversions_work():
    as_text = PERIODS.assign(month=PERIODS["month"].astype(str))
    assert _csv(as_text) == ["month,n", "2026-01,1", "2026-02,2"]

    as_date = PERIODS.assign(month=PERIODS["month"].dt.to_timestamp())
    rows = _xlsx(as_date)
    assert [r[0].date().isoformat() for r in rows[1:]] == ["2026-01-01", "2026-02-01"]


@pytest.mark.skipif(not hasattr(pa, "json_"), reason="pyarrow without arrow.json")
def test_arrow_json_is_text_and_still_written():
    """The one canonical extension whose storage is the value itself."""
    table = pa.table({"doc": pa.array(['{"a": 1}'], type=pa.json_())})
    assert _csv(table) == ["doc", '"{""a"": 1}"']
