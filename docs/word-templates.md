# Fill a Word template from Python

Most companies already have the Word template a document has to come out in: the quote, the
offer letter, the statement of work. Rebuilding it in code loses the styles, numbering and
layout someone spent time on, and text-replacement scripts break as soon as a placeholder is
split across formatting runs.

This guide fills the template you already have, without changing anything but its fields: one
document, then a batch from a CSV file, checked before anything is written.

```bash
pip install officeagent
```

## Get the sample template

The sample is a one-page quote with four fields and a table of line items.

```python
from urllib.request import urlretrieve

SAMPLES = "https://github.com/ilia-sokolov/officeagent-python/raw/main/docs/samples/"
urlretrieve(SAMPLES + "quote-template.docx", "quote-template.docx")
```

To use your own template, mark its fields in Word first:

- **A field** is a content control (on the Developer tab, **Controls**, then **Plain Text
  Content Control**; set its **Tag** under **Properties**) or a bookmark. The tag or the
  bookmark name is the field's name.
- **A table that repeats per record**, such as line items, has one row whose cells hold
  `{{FieldName}}` placeholders. That row is copied once per record, with its formatting.

## See what the template asks for

```python
import officeagent

found = officeagent.discover_template("quote-template.docx")
print([slot["name"] for slot in found["slots"]])

line_items = found["repeatingRows"][0]
print(line_items["tablePath"], line_items["fields"])
```

```text
['CustomerName', 'QuoteDate', 'QuoteNumber', 'ValidUntil']
table#0 ['Description', 'Quantity', 'UnitPrice']
```

## Fill one document

```python
with officeagent.open("quote-template.docx") as doc:
    doc.fill("QuoteNumber", "Q-2026-0142")
    doc.fill("QuoteDate", "14 December 2026")
    doc.fill("CustomerName", "Northwind Traders")
    doc.fill("ValidUntil", "13 January 2027")
    for change in doc.preview()["changes"]:
        print(change["before"], "->", change["after"])
    doc.save_as("quote-northwind.docx")
```

```text
[Quote number] -> Q-2026-0142
[Date] -> 14 December 2026
[Customer name] -> Northwind Traders
[Valid until] -> 13 January 2027
```

The template is only read; the filled copy is a new file. Each value takes the formatting of
the field it replaces, and everything around the fields is left as it was.

## Fill a batch from a CSV file

A batch fills the template once per item, including its line items. Here the data comes from a
CSV file with one row per line item, grouped by quote number:

```python
import csv

with open("quotes.csv", "w", newline="") as file:
    file.write(
        "QuoteNumber,CustomerName,Description,Quantity,UnitPrice\n"
        "Q-2026-0143,Contoso Ltd,Discovery workshop,2,\"1,800.00\"\n"
        "Q-2026-0143,Contoso Ltd,Implementation (days),15,950.00\n"
        "Q-2026-0144,Fabrikam Inc,Support (months),12,310.00\n"
    )

quotes = {}
with open("quotes.csv", newline="") as file:
    for row in csv.DictReader(file):
        quote = quotes.setdefault(row["QuoteNumber"], {"customer": row["CustomerName"], "lines": []})
        quote["lines"].append({key: row[key] for key in ("Description", "Quantity", "UnitPrice")})

items = [
    {
        "outputName": f"{number}.docx",
        "binding": {
            "values": {
                "QuoteNumber": number,
                "QuoteDate": "14 December 2026",
                "CustomerName": quote["customer"],
                "ValidUntil": "13 January 2027",
            },
            "repeatingTables": [{
                "tablePath": line_items["tablePath"],
                "templateRowIndex": line_items["templateRowIndex"],
                "records": quote["lines"],
            }],
        },
    }
    for number, quote in quotes.items()
]
```

Check the whole batch first. `preview_batch` writes nothing and returns a `token`; passing the
token to `populate` makes it refuse if the template or the batch changed since the check.

```python
from pathlib import Path

preview = officeagent.preview_batch("quote-template.docx", items)
print(preview["isValid"], [(item["outputName"], item["rowCount"]) for item in preview["items"]])

Path("quotes").mkdir(exist_ok=True)
written = officeagent.populate("quote-template.docx", items, "quotes", token=preview["token"])
print([Path(result["path"]).name for result in written])
```

```text
True [('Q-2026-0143.docx', 2), ('Q-2026-0144.docx', 1)]
['Q-2026-0143.docx', 'Q-2026-0144.docx']
```

The output folder must exist.

Each result also carries the file's `sha256` and a report of every field and row filled.

## A bad record stops the whole batch

A batch is all or nothing. If one item is invalid, `populate` raises `ValidationError` naming
every problem by output name, and writes no file at all:

```python
incomplete = [{"outputName": "Q-2026-0145.docx", "binding": {"values": {"QuoteNumber": "Q-2026-0145"}}}]
try:
    officeagent.populate("quote-template.docx", items + incomplete, "quotes", overwrite=True)
except officeagent.ValidationError as error:
    for problem in error.errors:
        print(problem["target"], problem["code"], problem["message"])
```

```text
Q-2026-0145.docx missing-template-value No value was supplied for template slot 'QuoteDate'.
Q-2026-0145.docx missing-template-value No value was supplied for template slot 'CustomerName'.
Q-2026-0145.docx missing-template-value No value was supplied for template slot 'ValidUntil'.
```

Fix or drop those items and submit the batch again. Nothing is left half done to clean up.

## Next

- [Update a PowerPoint deck](powerpoint.md) on the company master the same way.
- [Tracked changes in Word](word-tracked-changes.md), for documents that go through review.
- Try it on your own template in the browser with the
  [Colab notebook](https://colab.research.google.com/github/ilia-sokolov/officeagent-python/blob/main/notebooks/fill-your-template.ipynb).
