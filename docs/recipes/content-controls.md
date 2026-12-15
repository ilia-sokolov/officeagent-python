# Fill Word content controls and bookmarks with Python

Find the tags already present in a company quote and check a customer value without writing an unfinished quote.

Install with `python -m pip install officeagent`. Download into an empty working directory [quote-template.docx](../samples/quote-template.docx).

```python
import officeagent

with officeagent.open("quote-template.docx") as doc:
    print([slot["tag"] for slot in doc.slots])
    doc.fill("CustomerName", "Northwind Traders")
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"][0]["after"])
```

## Check the result

Expect Northwind Traders. On a template with only this field, call `doc.save_as("customer.docx")` inside the block. The sample also needs dates, a number and table rows. [Fill the whole quote](../word-templates.md).
