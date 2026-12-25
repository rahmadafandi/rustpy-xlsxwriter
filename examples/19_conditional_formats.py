"""Conditional formats per column: data bars, colour scales and highlight rules."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel, Format

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

rows = [
    {"team": "Alpha", "revenue": 52000, "margin": 0.31, "days_overdue": 0, "status": "OK"},
    {"team": "Beta", "revenue": 31000, "margin": 0.12, "days_overdue": 45, "status": "FAIL"},
    {"team": "Gamma", "revenue": 78000, "margin": 0.27, "days_overdue": 12, "status": "OK"},
    {"team": "Delta", "revenue": 18000, "margin": 0.05, "days_overdue": 60, "status": "FAIL"},
]

red_fill = Format().set_background_color("#FFC7CE").set_font_color("#9C0006")

(
    FastExcel(OUT / "conditional_formats.xlsx")
    .sheet(
        "Teams",
        rows,
        conditional_formats={
            "revenue": {"type": "data_bar", "color": "#638EC6"},
            "margin": {"type": "3_color_scale"},
            "days_overdue": {"type": "cell", "criteria": ">", "value": 30, "format": red_fill},
            "status": {"type": "text", "criteria": "contains", "value": "FAIL", "format": red_fill},
        },
    )
    .save()
)
print("✅ output/conditional_formats.xlsx created")
