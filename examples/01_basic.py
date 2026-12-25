"""Basic usage: write a single sheet from a list of dicts."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

records = [
    {"Name": "Alice", "Age": 30, "City": "New York"},
    {"Name": "Bob", "Age": 25, "City": "San Francisco"},
    {"Name": "Charlie", "Age": 35, "City": "Chicago"},
]

FastExcel(OUT / "basic.xlsx").sheet("Employees", records).save()
print("✅ output/basic.xlsx created")
