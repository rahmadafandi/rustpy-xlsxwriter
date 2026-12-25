"""Lock every sheet with a password. This is sheet protection: the file still opens without it."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

records = [
    {"Account": "Savings", "Balance": 12500.50},
    {"Account": "Checking", "Balance": 3200.75},
]

(
    FastExcel(OUT / "protected.xlsx", password="s3cret!")
    .format(float_format="0.00")
    .freeze(row=1)
    .sheet("Accounts", records)
    .save()
)
print("✅ output/protected.xlsx created (password protected)")
