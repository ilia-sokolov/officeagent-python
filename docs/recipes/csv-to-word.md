# Generate Word documents from CSV rows in Python

Group each customer’s line items by quote number, then validate the entire batch before creating the files.

Install with `python -m pip install officeagent`. Download into an empty working directory [quote-template.docx](../samples/quote-template.docx) and [quotes.csv](../samples/quotes.csv).

```python
import officeagent

import csv
import re
from pathlib import Path

template = "quote-template.docx"
row = officeagent.discover_template(template)["repeatingRows"][0]
groups = {}
with open("quotes.csv", newline="", encoding="utf-8") as data:
    for line in csv.DictReader(data):
        number = line.pop("QuoteNumber")
        name = line.pop("CustomerName")
        if not re.fullmatch(r"Q-[0-9]{4}-[0-9]{4}", number):
            raise ValueError(number)
        owner, lines = groups.setdefault(number, (name, []))
        if owner != name:
            raise ValueError(number)
        lines.append(line)

items = [{
    "outputName": f"{number}.docx",
    "binding": {
        "values": {"QuoteNumber": number, "CustomerName": name,
                   "QuoteDate": "14 December 2026", "ValidUntil": "13 January 2027"},
        "repeatingTables": [{"tablePath": row["tablePath"],
                             "templateRowIndex": row["templateRowIndex"], "records": lines}],
    },
} for number, (name, lines) in groups.items()]
check = officeagent.preview_batch(template, items)
if not check["isValid"]:
    raise ValueError(check["items"], check["diagnostics"])
print(check["items"])
Path("quotes").mkdir(exist_ok=True)
officeagent.populate(template, items, "quotes", token=check["token"])
```

## Check the result

Expect [Contoso with two lines](../outputs/Q-2026-0143.docx) and [Fabrikam with one](../outputs/Q-2026-0144.docx). Adapt the column names and dates to your template. [Handle missing values](../word-templates.md).
