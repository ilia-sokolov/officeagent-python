# Review a docxtpl contract with python-docx and OfficeAgent

A template owner supplies a Jinja field for the buyer. Render the approved facts first, then make the negotiable payment period a native Word revision. Use python-docx to read back the unchanged heading.

Run `python -m pip install officeagent "python-docx>=1.1" docxtpl`. Download [notice-template.docx](../samples/notice-template.docx) into an empty folder. It contains `{{ buyer }}` and the standard payment sentence.

```python
from docx import Document
from docxtpl import DocxTemplate
import officeagent

template = DocxTemplate("notice-template.docx")
template.render({"buyer": "Harbor & Co"}, autoescape=True)
template.save("draft.docx")

with officeagent.open("draft.docx", track_changes=True, author="Commercial team") as doc:
    if len(doc.find("fourteen days", case_sensitive=True)) != 1:
        raise ValueError("Check the rendered payment term")
    doc.replace("fourteen days", "twenty-one days")
    preview = doc.preview()
    if not preview["isValid"]:
        raise ValueError(preview["errors"])
    doc.save_as("negotiation.docx")

assert Document("negotiation.docx").paragraphs[0].text == "Terms for Harbor & Co"
with officeagent.open("negotiation.docx") as result:
    revisions = [n for n in result.nodes if n["kind"] == "revision"]
    assert len(revisions) == 2
    print([n["summary"] for n in revisions])
```

## Check the result

Compare [the draft](../outputs/draft.docx) and [the marked copy](../outputs/negotiation.docx). In Word, reject the proposed change and check the buyer name stays in place. Keep the revision-bearing file out of subsequent template rendering. If your application already generates DOCX with python-docx, start at `officeagent.open` on its saved output.

[Keep earlier reviews](preserve-review.md) · [Use Word content controls instead](content-controls.md)
