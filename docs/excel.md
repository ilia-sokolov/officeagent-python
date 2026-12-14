# Update an Excel workbook from Python

A pricing model, a forecast, a budget: the workbook has formulas, number formats, notes and
layout that people rely on, and the job is to change a few inputs. openpyxl's documentation
warns that it does not read everything in a workbook, so images and charts in an existing file
can be lost when it saves, and pandas does not keep formatting at all.

This guide changes only the cells you name. Formulas, styles and everything else in the
workbook stay as they were, and Excel recalculates the results when it opens the file.

```bash
pip install officeagent
```

## Get the sample workbook

A small pricing model: quantities and unit prices, line totals, a subtotal, a discount, VAT and
a total, all formulas.

```python
from urllib.request import urlretrieve

SAMPLES = "https://github.com/ilia-sokolov/officeagent-python/raw/main/docs/samples/"
urlretrieve(SAMPLES + "pricing-model.xlsx", "pricing-model.xlsx")
```

## Read the cells

```python
import officeagent

with officeagent.open("pricing-model.xlsx") as book:
    print([sheet["name"] for sheet in book.sheets])
    for cell in book.cells:
        print(cell["anchor"]["address"], cell["formattedValue"], cell["formula"] or "")
```

```text
['Pricing']
A1 Item
...
B2 12
C2 950
D2 11400 B2*C2
...
C6 Discount 7.5%
D6 -1275 -ROUND(D5*0.075,2)
C7 VAT 20%
D7 3145 ROUND((D5+D6)*0.2,2)
C8 Total
D8 18870 D5+D6+D7
```

Each cell has its stored value, the `formattedValue` Excel shows with the cell's number format,
and its formula. `book.find("Discount")` finds text in cells.

## Change inputs and formulas

```python
with officeagent.open("pricing-model.xlsx") as book:
    book.set_cell("Pricing", "B2", 15)
    book.set_cell("Pricing", "C6", "Discount 10%")
    book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
    book.add({"op": "comment", "target": {"sheetId": 1, "address": "D6"},
              "text": "Discount approved by sales on 12 December.", "author": "Sales ops"})

    for change in book.preview()["changes"]:       # nothing is written yet
        print(change["context"], "|", change["before"], "->", change["after"])

    book.save_as("pricing-model-v2.xlsx")
```

```text
Pricing!B2 | 12 -> 15
Pricing!C6 | Discount 7.5% -> Discount 10%
Pricing!D6 | -1275 -> =-ROUND(D5*0.1,2)
Pricing!D6 |  -> Discount approved by sales on 12 December.
```

- `set_cell` takes a sheet name or id, an A1 address, and a value or a `formula` (with or
  without the leading `=`). The cell keeps its style.
- Numbers and true/false are stored as numbers and Booleans; other values as text.
- The comment is a cell note, the kind Excel shows with a red corner.
- `save_as` writes a new file. `save()` writes over the original, and refuses if the file
  changed on disk since it was opened.

## When the results are calculated

officeagent does not calculate formulas. It marks the workbook so that Excel recalculates
everything when the file is opened, and clears the stale result of each formula it wrote.
Opened in Excel, the saved workbook shows the new totals:

| Cell | Before | After, in Excel |
| --- | --- | --- |
| D2 `=B2*C2` | 11,400 | 14,250 |
| D6 `=-ROUND(D5*0.1,2)` | -1,275 | -1,985 |
| D8 `=D5+D6+D7` | 18,870 | 21,438 |

A program that reads the file without calculating, such as pandas or openpyxl with
`data_only=True`, sees the results stored at the last calculation until Excel, or another
calculating program, opens and saves the file.

## Excel tables

For a range formatted as an Excel table, `book.append_rows(table, rows)` adds rows at the end,
copying the last row's formatting and growing the table. Table paths come from `book.tables`.
A table with a totals row is refused.

## Keep a report in step with the workbook

A Word report or a PowerPoint deck whose numbers come from this workbook can be updated from it
with `doc.refresh("pricing-model-v2.xlsx")`; see
[report refresh](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/report-refresh.md).

## Next

- [Update a PowerPoint deck](powerpoint.md), including the data behind its charts.
- [Give an AI agent these tools with LangChain](langchain.md).
