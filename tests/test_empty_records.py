"""No records but ``columns`` given: the header comes from ``columns``, as an
empty DataFrame's comes from its columns."""

import io
import warnings

import openpyxl
import pandas as pd
import pytest

from rustpy_xlsxwriter import write_worksheet

EMPTY_FRAME = pd.DataFrame({"a": pd.Series([], dtype=int), "b": pd.Series([], dtype=float)})


def _read(data, **kwargs):
    buf = io.BytesIO()
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        write_worksheet(data, buf, columns=["a", "b"], **kwargs)
    buf.seek(0)
    ws = openpyxl.load_workbook(buf).active
    return [[c.value for c in r] for r in ws.iter_rows()], ws.auto_filter.ref, list(ws.tables)


@pytest.mark.parametrize(
    "kwargs", [{}, {"table": True}, {"totals_row": {"b": "sum"}}, {"autofilter": True}]
)
def test_empty_records_match_an_empty_frame(kwargs):
    assert _read([], **kwargs) == _read(EMPTY_FRAME, **kwargs)
    assert _read(iter([]), **kwargs)[0] == [["a", "b"]]


def test_empty_records_without_columns_stay_empty():
    buf = io.BytesIO()
    write_worksheet([], buf, table=True)
    buf.seek(0)
    assert openpyxl.load_workbook(buf).active.max_row == 1
