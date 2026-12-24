# Change Excel formulas in Python without rebuilding the workbook

Change an input and the discount calculation without rewriting the sheet.

Install with `python -m pip install officeagent openpyxl`. Download into an empty working directory [pricing-model.xlsx](../samples/pricing-model.xlsx).

```python
from openpyxl import load_workbook
import officeagent

with officeagent.open("pricing-model.xlsx") as book:
    book.set_cell("Pricing", "B2", 15)
    book.set_cell("Pricing", "C6", "Discount 10%")
    book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
    report = book.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    print(report["changes"])
    book.save_as("updated.xlsx")

before = load_workbook("pricing-model.xlsx", data_only=False)
after = load_workbook("updated.xlsx", data_only=False)
assert after["Pricing"]["D6"].value == "=-ROUND(D5*0.1,2)"
assert after["Pricing"]["D6"].number_format == before["Pricing"]["D6"].number_format
assert after.sheetnames == before.sheetnames
before.close()
after.close()
```

## Calculate Excel formulas

[Calculate the new total in Python](excel-calculation.md#save-calculated-values-with-the-native-evaluator) with officeagent 0.2+ and a calculation-enabled engine. Check the report for errors and skipped cells before using totals. Ordinary saves request recalculation when Excel opens the file. Recalculate in Excel when coverage is incomplete.

## Check the result

Download [the edited workbook](../outputs/updated.xlsx). Check the style and formula in D6, then compare the [expected totals and cached values](../excel.md).
