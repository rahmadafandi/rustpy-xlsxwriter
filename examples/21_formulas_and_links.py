"""Computed columns, a totals row and clickable links."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

orders = [
    {"item": "Laptop", "qty": 2, "price": 1200.0, "link": "https://example.com/laptop"},
    {"item": "Mouse", "qty": 10, "price": 25.5, "link": "https://example.com/mouse"},
    {"item": "Monitor", "qty": 3, "price": 310.0, "link": "https://example.com/monitor"},
]

(
    FastExcel(OUT / "formulas_and_links.xlsx")
    .format(float_format="#,##0.00")
    .sheet(
        "Orders",
        orders,
        # {row} is the row being written, {first} the first data row.
        formula_columns={
            "total": "=B{row}*C{row}",
            "running": "=SUM(E${first}:E{row})",
        },
        totals_row={"qty": "sum", "total": "sum"},
        totals_label="Total",
        url_columns=["link"],
    )
    .save()
)
print("✅ output/formulas_and_links.xlsx created")
