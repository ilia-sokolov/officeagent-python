# Let an AI agent propose Word edits with human approval

Start with a fixed proposal to test the approval boundary without a model key. In an application, validate the model response before passing it to this code. Keep both paths under application control.

Install with `python -m pip install officeagent`. Download into an empty working directory [services-agreement.docx](../samples/services-agreement.docx).

```python
import officeagent

from hashlib import sha256
from pathlib import Path

source = Path("services-agreement.docx")
proposal = {"find": "thirty days", "replacement": "forty-five days"}
with officeagent.open(source, track_changes=True, author="Assistant") as doc:
    doc.replace(proposal["find"], proposal["replacement"])
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(source, "-> proposed.docx", report["changes"])
    if input("Save the displayed edits? [y/N] ").strip().lower() == "y":
        if sha256(source.read_bytes()).hexdigest() != doc.sha256:
            raise ValueError("Source changed during review")
        doc.save_as("proposed.docx")
```

## Check the result

Decline to discard the proposal, or approve and inspect clause 3. A change to the source during review requires a fresh preview. [Connect a model using LangChain](../langchain.md).
