# Fill a Word template from Python

Your sales team already maintains a quote in Word. Keep their template and use Python to
insert customer details and one table row per line item. Try one quote, then check an
entire CSV batch before writing any files.

[Template](samples/quote-template.docx) · [CSV](samples/quotes.csv) · [Completed quote](outputs/quote-northwind.docx) · [Two-line quote](outputs/Q-2026-0143.docx)

![Completed quotation with two line items](images/quote.png)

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
def quotation(number, customer, lines):
    return {
        "outputName": f"{number}.docx",
        "binding": {
            "values": {
                "QuoteNumber": number, "CustomerName": customer,
                "QuoteDate": "14 December 2026", "ValidUntil": "13 January 2027",
            },
            "repeatingTables": [{
                "tablePath": line_items["tablePath"],
                "templateRowIndex": line_items["templateRowIndex"],
                "records": lines,
            }],
        },
    }

item = quotation("Q-2026-0142", "Northwind Traders", [
    {"Description": "Design workshop", "Quantity": "2", "UnitPrice": "950.00"}
])
item["outputName"] = "quote-northwind.docx"
check = officeagent.preview_batch("quote-template.docx", [item])
if not check["isValid"]:
    raise ValueError(check["items"], check["diagnostics"])
print(check["items"])
officeagent.populate("quote-template.docx", [item], ".", token=check["token"])
```

Open `quote-northwind.docx`. The sample row should now contain a design workshop, quantity 2
and unit price 950.00. The terms below the table should still be there.
For a [template with scalar fields only](recipes/content-controls.md), use `doc.fill`.

## Fill a batch from a CSV file

A batch fills the template once per item, including its line items. Here the data comes from a
CSV file with one row per line item, grouped by quote number:

```python
import csv

urlretrieve(SAMPLES + "quotes.csv", "quotes.csv")
quotes = {}
with open("quotes.csv", newline="") as file:
    for row in csv.DictReader(file):
        quote = quotes.setdefault(row["QuoteNumber"], {"customer": row["CustomerName"], "lines": []})
        quote["lines"].append({key: row[key] for key in ("Description", "Quantity", "UnitPrice")})

items = [
    quotation(number, quote["customer"], quote["lines"])
    for number, quote in quotes.items()
]
```

Check the whole batch first. `preview_batch` writes nothing and returns a `token`; passing the
token to `populate` makes it refuse if the template or the batch changed since the check.

```python
from pathlib import Path

preview = officeagent.preview_batch("quote-template.docx", items)
if not preview["isValid"]:
    raise ValueError(preview["items"], preview["diagnostics"])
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
    valid = quotation("Q-2026-0146", "Contoso Ltd", quotes["Q-2026-0143"]["lines"])
    officeagent.populate("quote-template.docx", [valid] + incomplete, "quotes")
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
