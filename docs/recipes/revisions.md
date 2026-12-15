# Read, accept and reject tracked changes in Python

Review the revision list first. This sample accepts only the interest-rate revisions by OfficeAgent. Choose a reviewer explicitly on your own file.

Install with `python -m pip install officeagent`. Download into an empty working directory [services-agreement.docx](../samples/services-agreement.docx).

```python
import officeagent

with officeagent.open("services-agreement.docx") as doc:
    for node in doc.nodes:
        if node["kind"] == "revision":
            print(node["path"], node["summary"])
    doc.add({"op": "revision", "action": "Accept",
             "target": {"kind": "revision", "path": "author:OfficeAgent"}})
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    doc.save_as("result.docx")
```

## Check the result

Open result.docx and check that 3% is now plain text. To keep the earlier 2%, run again on the original with `"Reject"` and a different output path. A replacement has a deletion and insertion. Decide both together. [More on revision paths](../word-tracked-changes.md).
