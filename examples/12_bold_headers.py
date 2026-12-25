"""Make header row bold."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

records = [
    {"Name": "Alice", "Score": 95.5, "Grade": "A"},
    {"Name": "Bob", "Score": 88.0, "Grade": "B+"},
    {"Name": "Charlie", "Score": 72.3, "Grade": "B-"},
]

(FastExcel(OUT / "bold_headers.xlsx").format(bold_headers=True).sheet("Results", records).save())
print("✅ output/bold_headers.xlsx created (bold header row)")
