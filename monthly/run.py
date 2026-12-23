"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
import officeagent

with officeagent.open("quarterly-review.pptx") as deck:
    chart, = [n for n in deck.nodes if n["kind"] == "chart"]
    deck.fill("slide256/Title 1", "March management report")
    deck.fill("Subtitle 2", "January to March")
    deck.set_chart_data(chart["path"], ["Jan", "Feb", "Mar"], {
        "Revenue": [41, 44.5, 47], "Target": [40, 45, 50]})
    report = deck.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    deck.save_as("out/monthly.pptx")
