"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
import officeagent

import csv
import re

template = "quote-template.docx"
row = officeagent.discover_template(template)["repeatingRows"][0]
groups = {}
with open("quotes.csv", newline="", encoding="utf-8") as data:
    for line in csv.DictReader(data):
        number = line.pop("QuoteNumber")
        name = line.pop("CustomerName")
        if not re.fullmatch(r"Q-[0-9]{4}-[0-9]{4}", number):
            raise ValueError(number)
        owner, lines = groups.setdefault(number, (name, []))
        if owner != name:
            raise ValueError(number)
        lines.append(line)

items = [{
    "outputName": f"{number}.docx",
    "binding": {
        "values": {"QuoteNumber": number, "CustomerName": name,
                   "QuoteDate": "14 December 2026", "ValidUntil": "13 January 2027"},
        "repeatingTables": [{"tablePath": row["tablePath"],
                             "templateRowIndex": row["templateRowIndex"], "records": lines}],
    },
} for number, (name, lines) in groups.items()]
check = officeagent.preview_batch(template, items)
if not check["isValid"]:
    raise ValueError(check["items"], check["diagnostics"])
print(check["items"])
officeagent.populate(template, items, "out", token=check["token"])
