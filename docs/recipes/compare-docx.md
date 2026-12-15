# Compare two DOCX files and create a redline in Python

A customer sent back a clean contract. Mark the changed company name and term under their name. Keep the two open snapshots together so edits cannot drift onto a different input.

Install with `python -m pip install officeagent`. Download into an empty working directory [agreement-ours.docx](../outputs/agreement-ours.docx) and [agreement-theirs.docx](../outputs/agreement-theirs.docx).

```python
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
        doc.save_as("agreement-redline.docx")
    else:
        print("No changes to mark")
```

## Check the result

[Expected redline](../outputs/agreement-redline.docx) shows Ltd replaced by Group plc and twelve by twenty-four. Pending revisions or changes to comments, formatting or package structure can suppress the plan. Stop on diagnostics. See [how these two drafts were prepared](../word-tracked-changes.md).
