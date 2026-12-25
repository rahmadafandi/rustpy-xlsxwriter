"""Typed use of the public API, checked with ``mypy --strict`` in CI.

It is the documented usage with the options held in variables, which is where
invariant ``Dict``/``List`` parameters used to fail. ``main`` also runs it, so
the sample cannot drift into something the writers refuse.
"""

from __future__ import annotations

import datetime as dt
import gzip
import io
import pathlib
from collections.abc import Iterator

from rustpy_xlsxwriter import (
    Cells,
    Chart,
    ChartBase,
    ConditionalRule,
    DataValidation,
    FastExcel,
    FilterRule,
    Format,
    PageSetup,
    RichText,
    write_csv,
    write_worksheet,
    write_worksheets,
)

ROWS = [
    {"name": "Alice", "region": "North", "age": 30, "q1": 1.5},
    {"name": "Bob", "region": "South", "age": 25, "q1": 2.0},
]


def rows() -> Iterator[dict[str, object]]:
    yield from ROWS


def main(out: pathlib.Path) -> None:
    bold = Format().set_bold()
    widths = {"name": 22, "region": 12}
    positional_widths = [12, None, 8]
    heights = {0: 20}
    merges = [(0, 0, 0, 1, "People", bold)]
    column_formats = {"q1": Format().set_num_format("0.00")}
    keep = ["North", "South"]
    over: FilterRule = {"criteria": ">", "value": 3, "and": {"criteria": "<", "value": 90}}
    notes = {"q1": "first quarter"}
    cells: Cells = {
        "D1": "Report",
        "E1": RichText(("Total: ", bold), "2"),
        "F1": {"value": dt.date(2024, 1, 1), "format": bold},
    }
    rule: ConditionalRule = {"type": "cell", "criteria": ">", "value": 5, "format": bold}
    conditional_formats = {"age": rule}
    validation: DataValidation = {"type": "list", "values": ["North", "South"]}
    page_setup: PageSetup = {"fit_to_pages": (1, 0), "repeat_rows": 1, "print_area": [0, 0, 9, 3]}
    chart: Chart = {"type": "column", "series": ["age"], "categories": "name", "row": 4}
    overview: ChartBase = {"type": "pie", "series": ["q1"], "categories": "name"}

    write_worksheet(
        ROWS,
        out / "one.xlsx",
        header_row=1,
        column_widths=widths,
        row_heights=heights,
        merge_ranges=merges,
        column_formats=column_formats,
        autofilter={"region": keep, "age": over},
        notes=notes,
        cells=cells,
        conditional_formats=conditional_formats,
        data_validations={"region": validation},
        page_setup=page_setup,
        charts=(chart,),
        totals_row={"age": "sum"},
        url_columns=("name",),
        ignore_errors=("age",),
    )
    write_worksheet(rows(), str(out / "gen.xlsx"), column_widths=positional_widths)

    freeze_panes = {"general": {"row": 1, "col": 0}}
    write_worksheets(
        [("People", ROWS), ("More", ROWS)],
        out / "many.xlsx",
        freeze_panes=freeze_panes,
        column_width={"People": 10, "More": None},
        column_widths={"People": widths},
        table={"More": True},
    )

    (
        FastExcel(out / "builder.xlsx", properties={"title": "People"})
        .format(float_format="0.00", bold_headers=True)
        .freeze(row=1)
        .chartsheet("Overview", "People", overview)
        .sheet("People", ROWS, header_row=1, column_widths=widths, cells=cells)
        .save()
    )
    with FastExcel(out / "with.csv") as excel:
        excel.sheet("People", ROWS)

    buffer = io.BytesIO()
    FastExcel(buffer, output_format="csv").sheet("People", ROWS).save()
    with open(out / "file.xlsx", "wb") as handle:
        write_worksheet(ROWS, handle)
    with gzip.open(out / "people.csv.gz", "wb") as compressed:
        write_csv(ROWS, compressed, columns=("name", "age"))


def _misspelled_keys_are_caught() -> None:
    """Never run: the ignore turns unused, failing ``--strict``, if the typo ever type-checks."""
    typo: PageSetup = {"landscap": True}  # type: ignore[typeddict-unknown-key]
    write_worksheet(ROWS, io.BytesIO(), page_setup=typo)
