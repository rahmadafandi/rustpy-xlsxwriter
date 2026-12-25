"""Write multiple sheets in a single file."""

from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

employees = [
    {"Name": "Alice", "Age": 30, "Department": "Engineering"},
    {"Name": "Bob", "Age": 25, "Department": "Marketing"},
]

inventory = [
    {"Product": "Laptop", "Price": 1200.00, "Stock": 50},
    {"Product": "Phone", "Price": 800.00, "Stock": 120},
    {"Product": "Tablet", "Price": 450.00, "Stock": 80},
]

(FastExcel(OUT / "multi.xlsx").sheet("Employees", employees).sheet("Inventory", inventory).save())
print("✅ output/multi.xlsx created with 2 sheets")
