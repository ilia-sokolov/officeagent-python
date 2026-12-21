# Preserve existing revisions and comments when editing a DOCX in Python

Legal wants a longer payment period. Use python-docx to locate the paragraph and OfficeAgent to add a revision. Keep the interest-rate revision pending and leave the liability question attached. Compare the review history before and after the edit.

Run `python -m pip install officeagent python-docx` and download [services-agreement.docx](../samples/services-agreement.docx) into an empty folder.

```python
from collections import Counter
from docx import Document
import officeagent

source = "services-agreement.docx"
clause, = [p for p in Document(source).paragraphs if "thirty days" in p.text]
print(clause.text)

def history(doc):
    return Counter(n["summary"] for n in doc.nodes
                   if n["kind"] in {"revision", "comment"})

with officeagent.open(source, track_changes=True, author="Dana") as doc:
    before = history(doc)
    if len(doc.find("thirty days", case_sensitive=True)) != 1:
        raise ValueError("Confirm the clause to change")
    doc.replace("thirty days", "sixty days")
    preview = doc.preview()
    if not preview["isValid"]:
        raise ValueError(preview["errors"])
    doc.save_as("term.docx")

with officeagent.open("term.docx") as copy:
    after = history(copy)
    if before - after or sum((after - before).values()) != 2:
        raise ValueError("Review the original markup and the new revision pair")
    print(after - before)
```

## Check the result

In [term.docx](../outputs/term.docx), reject only Dana’s edit in a scratch copy. The payment period should return to thirty days. Check the original comment range and formatting in Word. The python-docx paragraph view can omit text inside tracked changes. Use it to find the unmarked clause and check the revision nodes separately. Matching summaries cannot prove the anchors stayed in place. [Add a separate question](tracked-changes.md).
