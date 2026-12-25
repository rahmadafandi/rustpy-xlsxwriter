"""Every ``write_worksheets`` parameter is reachable through ``FastExcel``."""

import inspect

from rustpy_xlsxwriter import FastExcel, write_worksheets

# Reached under another name, by the method in the value.
ELSEWHERE = {
    "records_with_sheet_name": "sheet(name, data)",
    "file_name": "FastExcel(target)",
    "freeze_panes": "freeze(row, col, sheet)",
    "chartsheets": "chartsheet(name, source, chart)",
}


def test_every_parameter_is_reachable():
    params = set(inspect.signature(write_worksheets).parameters)
    builder = set()
    for method in (
        FastExcel.__init__,
        FastExcel.format,
        FastExcel.freeze,
        FastExcel.sheet,
        FastExcel.chartsheet,
    ):
        builder |= set(inspect.signature(method).parameters)
    assert params - builder - set(ELSEWHERE) == set()
    # The allowlist names only real parameters, so it cannot hide a rename.
    assert set(ELSEWHERE) <= params
