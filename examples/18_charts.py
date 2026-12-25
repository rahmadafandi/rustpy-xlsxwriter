"""Charts built from the sheet's own columns, named by header."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

rows = [
    {"month": "Jan", "sales": 120, "margin": 0.21},
    {"month": "Feb", "sales": 135, "margin": 0.24},
    {"month": "Mar", "sales": 160, "margin": 0.22},
    {"month": "Apr", "sales": 150, "margin": 0.27},
    {"month": "May", "sales": 190, "margin": 0.30},
]

charts = [
    {
        "type": "column",
        "series": ["sales"],
        "categories": "month",
        "title": "Monthly sales",
        "y_axis": "Units",
    },
    {
        "type": "line",
        "categories": "month",
        "title": "Sales and margin",
        "y2_axis": "Margin",
        "series": [
            {"values": "sales", "trendline": {"type": "linear"}},
            {"values": "margin", "secondary_axis": True},
        ],
    },
]

FastExcel(OUT / "charts.xlsx").sheet("Sales", rows, charts=charts).save()
print("✅ output/charts.xlsx created (a column chart and a line chart)")
