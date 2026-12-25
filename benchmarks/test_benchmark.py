"""Regression benchmarks for rustpy-xlsxwriter alone, with pytest-benchmark.

They time small, fixed workloads into a memory buffer, so a run takes seconds
and the numbers move only when the code does. The comparison against
xlsxwriter in the README comes from ``benchmark.py`` instead.

    make bench-save      # record a baseline, e.g. on master
    make bench-compare   # rerun and compare against the last saved run
"""

import datetime as dt
import io

import pytest

from rustpy_xlsxwriter import FastExcel, Format, write_csv

ROWS = 50_000


def _records(n: int) -> list:
    base = dt.datetime(2024, 1, 1)
    return [
        {
            "id": i,
            "name": f"customer {i}",
            "amount": i * 1.25,
            "active": i % 3 == 0,
            "joined": base + dt.timedelta(minutes=i),
            "note": None if i % 5 else "follow up",
        }
        for i in range(n)
    ]


@pytest.fixture(scope="module")
def records():
    return _records(ROWS)


@pytest.fixture(scope="module")
def pandas_df(records):
    pd = pytest.importorskip("pandas")
    return pd.DataFrame(records)


@pytest.fixture(scope="module")
def polars_df(records):
    pl = pytest.importorskip("polars")
    return pl.DataFrame(records)


def _xlsx(data, **sheet_options) -> None:
    FastExcel(io.BytesIO()).sheet("Data", data, **sheet_options).save()


@pytest.mark.benchmark(group="xlsx")
def test_xlsx_records(benchmark, records):
    benchmark(_xlsx, records)


@pytest.mark.benchmark(group="xlsx")
def test_xlsx_records_styled(benchmark, records):
    money = Format().set_num_format("#,##0.00").set_bold()
    benchmark(_xlsx, records, banded_rows="#F2F2F2", column_formats={"amount": money})


@pytest.mark.benchmark(group="xlsx")
def test_xlsx_pandas(benchmark, pandas_df):
    benchmark(_xlsx, pandas_df)


@pytest.mark.benchmark(group="xlsx")
def test_xlsx_polars(benchmark, polars_df):
    benchmark(_xlsx, polars_df)


@pytest.mark.benchmark(group="csv")
def test_csv_records(benchmark, records):
    benchmark(lambda: write_csv(records, io.BytesIO()))


@pytest.mark.benchmark(group="csv")
def test_csv_pandas(benchmark, pandas_df):
    benchmark(lambda: write_csv(pandas_df, io.BytesIO()))
