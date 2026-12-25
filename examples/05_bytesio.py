"""Write to an in-memory buffer instead of a file.

Useful for web frameworks (Flask, FastAPI, Django) where you want
to stream the file as an HTTP response without writing to disk.
"""

import io
from pathlib import Path

from rustpy_xlsxwriter import FastExcel

OUT = Path(__file__).with_name("output")
OUT.mkdir(exist_ok=True)

buf = io.BytesIO()
FastExcel(buf).sheet("Sheet1", [{"Name": "Alice", "Age": 30}]).save()

xlsx_bytes = buf.getvalue()
print(f"✅ Generated {len(xlsx_bytes)} bytes in memory")

# Example: save buffer to file (simulating HTTP response)
with open(OUT / "from_buffer.xlsx", "wb") as f:
    f.write(xlsx_bytes)
print("✅ output/from_buffer.xlsx written from buffer")
