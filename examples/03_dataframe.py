"""Write a Pandas DataFrame to Excel."""

from pathlib import Path

import pandas as pd

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

df = pd.DataFrame(
    {
        "Name": ["Alice", "Bob", "Charlie"],
        "Score": [95.678, 88.123, 72.456],
        "Passed": [True, True, False],
    }
)

# Basic
FastExcel(OUT / "dataframe.xlsx").sheet("Results", df).save()
print("✅ output/dataframe.xlsx created")

# With float formatting and bold index columns
(
    FastExcel(OUT / "dataframe_styled.xlsx")
    .format(float_format="0.00", index_columns=["Name"])
    .sheet("Results", df)
    .save()
)
print("✅ output/dataframe_styled.xlsx created (float_format + bold index)")
