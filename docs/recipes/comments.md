# Reply to an existing Word comment thread in Python

Add a question and reply to the existing liability thread. This example resolves the original thread in a separate batch.

Install with `python -m pip install officeagent`. Download into an empty working directory [services-agreement.docx](../samples/services-agreement.docx).

```python
import officeagent

with officeagent.open("services-agreement.docx") as doc:
    target = {"kind": "comment", "path": "comment#1"}
    print([n["summary"] for n in doc.nodes if n["path"] == target["path"]])
    doc.comment("each undisputed invoice", "Who approves it?", author="Alex")
    doc.add({"op": "comment", "target": target, "action": "Reply",
             "author": "Alex", "text": "The twelve-month cap is acceptable."})
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    doc.apply()
    doc.add({"op": "comment", "target": target, "action": "Resolve"})
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    doc.save_as("thread.docx")
```

## Check the result

Open [the reviewed document](../outputs/thread.docx). Check the reply in the resolved thread and the separate invoice question. Look up comment paths in `doc.nodes` for each new file. [Review a contract](../word-tracked-changes.md).
