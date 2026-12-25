"""Use FastExcel as a context manager for auto-save.

The file is automatically saved when exiting the `with` block.
If an exception occurs, the file is NOT saved.
"""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

records = [
    {"Name": "Alice", "Age": 30},
    {"Name": "Bob", "Age": 25},
]

# Auto-saves on exit
with FastExcel(OUT / "context.xlsx") as f:
    f.format(bold_headers=True)
    f.freeze(row=1)
    f.sheet("Users", records)

print("✅ output/context.xlsx created (auto-saved via context manager)")

# Exception safety: file is NOT saved if an error occurs
try:
    with FastExcel(OUT / "should_not_exist.xlsx") as f:
        f.sheet("Data", records)
        raise ValueError("Something went wrong!")
except ValueError:
    pass


assert not (OUT / "should_not_exist.xlsx").exists()
print("✅ Confirmed: file not created when exception occurred")
