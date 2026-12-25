"""An Excel table: filter buttons, striped rows and a totals row that follows the filter."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

sales = [
    {"region": "North", "units": 120, "amount": 2400.0},
    {"region": "South", "units": 80, "amount": 1650.5},
    {"region": "East", "units": 150, "amount": 3120.0},
    {"region": "West", "units": 95, "amount": 1980.25},
]

(
    FastExcel(OUT / "tables.xlsx")
    .sheet(
        "Sales",
        sales,
        table={"name": "Sales", "style": "medium2"},
        totals_row={"units": "sum", "amount": "sum"},
        totals_label="Total",
    )
    .save()
)
print("✅ output/tables.xlsx created (table Sales with a totals row)")
