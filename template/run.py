"""Run from this example directory. All inputs are synthetic."""
from pathlib import Path

Path("out").mkdir(exist_ok=True)
from pptx import Presentation
import officeagent

source = "quarterly-review.pptx"
original = Presentation(source)
slide = original.slides[0]
title = f"slide{slide.slide_id}/{slide.shapes.title.name}"
with officeagent.open(source) as deck:
    tags = [s["tag"] for s in deck.slots]
    if tags.count(title) != 1:
        raise ValueError(tags)
    deck.fill(title, "Annual client review")
    deck.fill("Subtitle 2", "Contoso Ltd")
    report = deck.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    deck.save_as("out/client.pptx")

saved = Presentation("out/client.pptx")
assert len(saved.slides) == len(original.slides)
assert saved.slides[0].shapes.title.text == "Annual client review"
assert any(s.has_text_frame and s.text == "Contoso Ltd" for s in saved.slides[0].shapes)
