"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
import officeagent

with officeagent.open("services-agreement.docx", track_changes=True, author="Legal review") as doc:
    doc.replace("thirty days", "forty-five days")
    doc.comment("each undisputed invoice", "Who approves payment?", author="Legal review")
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    doc.save_as("out/reviewed.docx")
