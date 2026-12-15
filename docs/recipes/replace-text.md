# Replace text in Word while keeping surrounding formatting

Edit the term inside a formatted document. The longer search phrase picks the correct occurrence of twelve. Minimal granularity narrows the revision.

Install with `python -m pip install officeagent`. Download into an empty working directory [services-agreement.docx](../samples/services-agreement.docx).

```python
import officeagent

with officeagent.open("services-agreement.docx", track_changes=True, author="Legal review") as doc:
    doc.add({"op": "changeText", "target": {"find": "continues for twelve months unless"},
             "with": "continues for twenty-four months unless", "granularity": "Minimal"})
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    doc.save_as("result.docx")
```

## Check the result

Check that only twelve changes. Inspect mixed-format runs visually in your own file. For direct edits omit `track_changes=True`. [Handle repeated matches](../agents.md).
