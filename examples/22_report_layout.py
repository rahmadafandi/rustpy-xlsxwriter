"""A printable report: a title above the data, rich text, banding and page setup."""

import datetime
from pathlib import Path

from rustpy_xlsxwriter import FastExcel, Format, RichText

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

rows = [{"id": i, "customer": f"Customer {i}", "amount": i * 17.5} for i in range(1, 61)]

title = Format().set_bold().set_font_size(16)
bold = Format().set_bold()
header = Format().set_bold().set_background_color("#1F4E78").set_font_color("white")

(
    FastExcel(OUT / "report_layout.xlsx")
    .freeze(row=3)
    .sheet(
        "Report",
        rows,
        header_row=2,  # rows 0 and 1 hold the title
        cells={
            "A1": {"value": "Quarterly customer report", "format": title},
            "A2": RichText(("Generated: ", bold), datetime.date.today().isoformat()),
        },
        header_format=header,
        banded_rows="#F2F2F2",
        column_widths={"customer": 24},
        page_setup={
            "landscape": True,
            "fit_to_pages": (1, 0),  # one page wide, as many tall as needed
            "repeat_rows": 2,  # the header row on every printed page
            "footer": "&RPage &P of &N",
        },
    )
    .save()
)
print("✅ output/report_layout.xlsx created")
