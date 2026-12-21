# Refresh a PowerPoint chart from an Excel workbook in Python

Read quarterly results with openpyxl and update the native chart and embedded workbook with OfficeAgent. This example requires literal values so an old Excel cache cannot silently feed the presentation.

Run `python -m pip install officeagent openpyxl` and download [results.xlsx](../samples/results.xlsx) and [quarterly-review.pptx](../samples/quarterly-review.pptx) into an empty folder.

```python
from math import isfinite
from openpyxl import load_workbook
import officeagent

book = load_workbook("results.xlsx", read_only=True, data_only=False)
try:
    sheet = book["Quarterly"]
    if [c.value for c in sheet[1]][:3] != ["Quarter", "Revenue", "Target"]:
        raise ValueError("Check column names and order")
    rows = list(sheet.iter_rows(min_row=2, max_row=5, max_col=3, values_only=True))
finally:
    book.close()
if [r[0] for r in rows] != ["Q1", "Q2", "Q3", "Q4"]:
    raise ValueError("Check the quarter order")
if not all(type(v) in (float, int) and isfinite(v) for row in rows for v in row[1:]):
    raise ValueError("Supply verified numbers for Revenue and Target")

with officeagent.open("quarterly-review.pptx") as deck:
    chart, = [n for n in deck.nodes if n["kind"] == "chart"]
    deck.set_chart_data(chart["path"], [r[0] for r in rows], {
        "Revenue": [r[1] for r in rows], "Target": [r[2] for r in rows],
    })
    preview = deck.preview()
    if not preview["isValid"]:
        raise ValueError(preview["errors"])
    deck.save_as("from-excel.pptx")
```

## Check the result

Open [from-excel.pptx](../outputs/from-excel.pptx) and use **Edit Data**. Check both series against columns B and C. This is a snapshot, so rerun the script when the source changes. For formula inputs, [verify calculated results](excel-calculation.md) before exporting literal values.
