# Fill a corporate PowerPoint template with Python and python-pptx

Use python-pptx to identify the first slide and verify the saved title. OfficeAgent fills the existing named fields. No slide needs to be rebuilt.

Run `python -m pip install officeagent python-pptx` and download [quarterly-review.pptx](../samples/quarterly-review.pptx) into an empty folder.

```python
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
    deck.save_as("client.pptx")

saved = Presentation("client.pptx")
assert len(saved.slides) == len(original.slides)
assert saved.slides[0].shapes.title.text == "Annual client review"
assert any(s.has_text_frame and s.text == "Contoso Ltd" for s in saved.slides[0].shapes)
```

## Check the result

Compare [client.pptx](../outputs/client.pptx) with the original. Check the master, logo and title wrapping. Inspect `deck.slots` on your own template and qualify repeated names by slide ID. [Refresh the chart separately](powerpoint-chart.md).
