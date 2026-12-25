import io
import random
import zipfile
from typing import Any, Dict, List

import openpyxl
import pytest
from faker import Faker

XLSX_MAGIC = b"PK\x03\x04"


def load_sheet(target, sheet=None):
    """A written workbook's sheet (the active one by default), from a path or buffer."""
    if hasattr(target, "seek"):
        target.seek(0)
    wb = openpyxl.load_workbook(target)
    return wb[sheet] if sheet else wb.active


def sheet_values(target, sheet=None):
    """Every row of a written sheet, as tuples of cell values."""
    return list(load_sheet(target, sheet).values)


def csv_lines(data, **kwargs):
    """`data` written by write_csv, as decoded lines."""
    from rustpy_xlsxwriter import write_csv

    buf = io.BytesIO()
    write_csv(data, buf, **kwargs)
    return buf.getvalue().decode().splitlines()


def sheet_xml(target, part="xl/worksheets/sheet1.xml"):
    """One part of a written workbook, from a path or buffer, as text."""
    if hasattr(target, "seek"):
        target.seek(0)
    return zipfile.ZipFile(target).read(part).decode()


class Positional:
    """For a stub frame with `columns` and `__getitem__`: the positional reads
    the column-by-column writer uses, pandas' `iloc[:, i]` and polars'
    `to_series(i)`."""

    @property
    def iloc(self):
        frame = self

        class _ILoc:
            def __getitem__(self, key):
                return frame[frame.columns[key[1]]]

        return _ILoc()

    def to_series(self, i):
        return self.get_column(self.columns[i])


class StubSeries:
    """A column of a stub frame: the reads the column-by-column writer uses,
    one block of rows at a time (pandas' `iloc[a:b]`, polars' `slice`)."""

    def __init__(self, values):
        self._values = list(values)

    def tolist(self):
        return list(self._values)

    to_list = tolist

    def slice(self, offset, length):
        return StubSeries(self._values[offset : offset + length])

    @property
    def iloc(self):
        values = self._values

        class _Rows:
            def __getitem__(self, rows):
                return StubSeries(values[rows])

        return _Rows()


def _make_record(fake: Faker) -> Dict[str, Any]:
    return {
        "name": fake.name(),
        "email": fake.email(),
        "address": fake.address() if random.random() > 0.2 else None,
        "phone": fake.phone_number() if random.random() > 0.2 else None,
        "date": fake.date() if random.random() > 0.2 else None,
        "numeric_int": random.randint(-1000, 1000),
        "numeric_float": round(random.uniform(-100.0, 100.0), 2),
        "text": fake.text(max_nb_chars=50) if random.random() > 0.2 else None,
        "boolean": random.choice([True, False, None]),
        "datetime": fake.date_time() if random.random() > 0.2 else None,
        "timestamp": fake.date_time() if random.random() > 0.2 else None,
        "time": fake.time() if random.random() > 0.2 else None,
        # Records refuse nested values; this is the text they used to become.
        "dict": str({"name": fake.name(), "email": fake.email()}),
    }


def generate_records(count: int) -> List[Dict[str, Any]]:
    fake = Faker()
    fake.seed_instance(42)
    random.seed(42)
    base = [_make_record(fake) for _ in range(min(20, count))]
    return (base * (count // len(base) + 1))[:count]


@pytest.fixture
def small_records():
    """10 records for quick unit tests."""
    return generate_records(10)


@pytest.fixture
def medium_records():
    """1000 records for moderate tests."""
    return generate_records(1000)


class _Polars:
    """polars, imported on first use: a test that touches it is skipped where
    polars has no wheel (free-threaded builds) instead of its whole module.
    Use it only inside a test or a lambda, never at import time."""

    def __getattr__(self, name):
        if name.startswith("_"):  # pytest probes collected names for markers
            raise AttributeError(name)
        return getattr(pytest.importorskip("polars"), name)


pl = _Polars()
