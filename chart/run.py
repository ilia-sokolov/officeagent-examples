"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
from math import isfinite
from openpyxl import load_workbook
import officeagent

book = load_workbook("results.xlsx", read_only=True, data_only=False)
try:
    sheet = book["Quarterly"]
    if [c.value for c in sheet[1]][:3] != ["Quarter", "Revenue", "Target"]:
        raise ValueError("Check column names and order")
    rows = list(sheet.iter_rows(min_row=2, max_row=5, max_col=3, values_only=True))
finally:
    book.close()
if [r[0] for r in rows] != ["Q1", "Q2", "Q3", "Q4"]:
    raise ValueError("Check the quarter order")
if not all(type(v) in (float, int) and isfinite(v) for row in rows for v in row[1:]):
    raise ValueError("Supply verified numbers for Revenue and Target")

with officeagent.open("quarterly-review.pptx") as deck:
    chart, = [n for n in deck.nodes if n["kind"] == "chart"]
    deck.set_chart_data(chart["path"], [r[0] for r in rows], {
        "Revenue": [r[1] for r in rows], "Target": [r[2] for r in rows],
    })
    preview = deck.preview()
    if not preview["isValid"]:
        raise ValueError(preview["errors"])
    deck.save_as("out/from-excel.pptx")
