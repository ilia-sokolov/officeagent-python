# Create Word tracked changes in Python without Microsoft Word

Give the other party a Word revision they can accept or reject. The script downloads the sample in memory. It leaves the original alone.

Install with `python -m pip install officeagent`. Sample file [services-agreement.docx](../samples/services-agreement.docx).

```python
from urllib.request import urlopen
import officeagent

url = "https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/samples/services-agreement.docx"
with urlopen(url, timeout=30) as response:
    contract = response.read()

with officeagent.open(contract, name="contract.docx", track_changes=True, author="Legal review") as doc:
    doc.replace("thirty days", "forty-five days")
    doc.comment("each undisputed invoice", "Can we agree on 45 days?", author="Legal review")
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    for change in report["changes"]:
        print(change["verb"], change["context"], "->", change["after"])
    doc.save_as("reviewed.docx")
```

## Check the result

Look for the payment edit and the attached question in clause 3. [Download the result](../outputs/reviewed.docx) or [continue with a full review](../word-tracked-changes.md).

![Marked payment clause](../images/payment.png)
