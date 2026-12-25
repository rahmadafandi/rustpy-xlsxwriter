"""Data validation: a dropdown and numeric rules on the cells people fill in."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

tasks = [
    {"task": "Write spec", "status": "open", "qty": 1, "score": 80},
    {"task": "Review PR", "status": "blocked", "qty": 2, "score": 65},
    {"task": "Release", "status": "closed", "qty": 1, "score": 95},
]

(
    FastExcel(OUT / "data_validation.xlsx")
    .sheet(
        "Tasks",
        tasks,
        data_validations={
            "status": {
                "type": "list",
                "values": ["open", "closed", "blocked"],
                "input_message": "Pick one",
            },
            "qty": {
                "type": "whole_number",
                "criteria": ">=",
                "value": 0,
                "error_message": "Quantity cannot be negative",
            },
            "score": {"type": "decimal", "criteria": "between", "min": 0, "max": 100},
        },
    )
    .save()
)
print("✅ output/data_validation.xlsx created (try typing a negative qty in Excel)")
