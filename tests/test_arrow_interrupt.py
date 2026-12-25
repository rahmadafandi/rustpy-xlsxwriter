"""An interrupt or MemoryError raised by the Arrow export is not a reason to
fall back to the column-by-column writer: it reaches the caller as raised."""

import io

import pytest

from rustpy_xlsxwriter import write_worksheet


class _Frame:
    """Looks like a DataFrame to the fallback, whose export raises."""

    columns = ["a"]
    dtypes = ["int64"]

    def __init__(self, exc):
        self.exc = exc

    def __len__(self):
        return 1

    def __arrow_c_stream__(self, requested_schema=None):
        raise self.exc


@pytest.mark.parametrize("exc", [KeyboardInterrupt, MemoryError, SystemExit])
def test_propagates(exc):
    with pytest.raises(exc):
        write_worksheet(_Frame(exc()), io.BytesIO())
