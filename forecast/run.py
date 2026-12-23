"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
import formulas
import officeagent
from openpyxl import load_workbook

with officeagent.open("pricing-model.xlsx") as book:
    book.set_cell("Pricing", "B2", 15)
    book.set_cell("Pricing", "C6", "Discount 10%")
    book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
    preview = book.preview()
    if not preview["isValid"]:
        raise ValueError(preview["errors"])
    if hasattr(book, "calculate") and officeagent.default_client().capabilities().get("formulaCalculation"):
        report = book.calculate()
        if not report.complete:
            raise ValueError(report)
        print("Native calculation updated supported caches.")
    else:
        print("Using the separate formulas evaluator. Saved caches may be stale.")
    book.save_as("out/forecast.xlsx")

cached = load_workbook("out/forecast.xlsx", data_only=True, read_only=True)
try:
    print("Stored D8", cached["Pricing"]["D8"].value)
finally:
    cached.close()

values = formulas.ExcelModel().loads("out/forecast.xlsx").finish().calculate()
total = values["'[forecast.xlsx]PRICING'!D8"].value[0, 0]
if total != 21438:
    raise ValueError(f"Unexpected result for the sample model: {total}")
print("Calculated D8", total)
