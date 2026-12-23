"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
import officeagent

with officeagent.open("agreement-ours.docx", track_changes=True, author="Northwind legal") as doc:
    with officeagent.open("agreement-theirs.docx") as revised:
        result = officeagent.compare(doc, revised)
    if not result["isComplete"] or result["plan"] is None:
        raise ValueError(result["diagnostics"])
    if doc.sha256 != result["originalSha256"]:
        raise ValueError("Compare the current original again")
    for operation in result["plan"]["operations"]:
        if operation["op"] == "changeText":
            operation = {**operation, "granularity": "Minimal"}
        doc.add(operation)
    if doc.pending:
        report = doc.preview()
        if not report["isValid"]:
            raise ValueError(report["errors"])
        for change in report["changes"]:
            print(change["before"], "->", change["after"])
        doc.save_as("out/agreement-redline.docx")
    else:
        print("No changes to mark")
