"""Run from the root after the examples. No Office installation required."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
from pptx import Presentation


def check(folder, variant):
    root = Path(folder) / variant
    if folder == "forecast":
        workbook = load_workbook(root / "forecast.xlsx")
        sheet = workbook["Pricing"]
        assert sheet["B2"].value == 15 and sheet["D6"].value == "=-ROUND(D5*0.1,2)"
        workbook.close()
        if variant == "out/csharp":
            saved = load_workbook(root / "forecast.xlsx", data_only=True)
            assert saved["Pricing"]["D8"].value == 21438
            saved.close()
    elif folder in ("template", "chart", "monthly"):
        path, = root.glob("*.pptx")
        deck = Presentation(path)
        assert len(deck.slides) == len(Presentation(Path(folder) / "quarterly-review.pptx").slides)
        if folder in ("monthly", "template"):
            title = "March management report" if folder == "monthly" else "Annual client review"
            assert deck.slides[0].shapes.title.text == title
        if folder in ("monthly", "chart"):
            chart, = [s.chart for slide in deck.slides for s in slide.shapes if s.has_chart]
            assert [s.name for s in chart.series] == ["Revenue", "Target"]
            assert [s.values[-1] for s in chart.series] == ([47, 50] if folder == "monthly" else [52.5, 52])
            assert [c.label for c in chart.plots[0].categories] == (
                ["Jan", "Feb", "Mar"] if folder == "monthly" else ["Q1", "Q2", "Q3", "Q4"])
    else:
        def document(name):
            with ZipFile(root / name) as package:
                return ET.fromstring(package.read("word/document.xml"))
        if folder == "quotes":
            first = " ".join(document("Q-2026-0143.docx").itertext())
            second = " ".join(document("Q-2026-0144.docx").itertext())
            assert all(x in first for x in ["Contoso", "Discovery workshop", "Implementation"])
            assert "Fabrikam" not in first and "Contoso" not in second
            assert "Support" in second and "Fabrikam" in second
        else:
            tree = document("reviewed.docx" if folder == "contract" else "agreement-redline.docx")
            inserted = " ".join("".join(node.itertext()) for node in tree.findall(".//{*}ins"))
            assert tree.findall(".//{*}del")
            if folder == "contract":
                assert "forty-five days" in inserted
                with ZipFile(root / "reviewed.docx") as package:
                    assert b"Who approves payment?" in package.read("word/comments.xml")
            else:
                assert "Group plc" in inserted and "twenty-four" in inserted


for example in ("contract", "compare", "forecast", "template", "monthly", "chart", "quotes"):
    for path in ("expected", "out", "out/csharp"):
        check(example, path)
    print(example, "verified")
