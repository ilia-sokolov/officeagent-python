# Recalculate Excel formulas in Python without opening Excel

Change the consulting days from 12 to 15 and the discount to 10%, then check that D8 moves from **18,870** to **21,438**. A formula cell can still hold an old result after an edit.

Install with `python -m pip install "officeagent>=0.2,<1" openpyxl`. Start with [pricing-model.xlsx](../samples/pricing-model.xlsx) in a fresh directory. Compare your result with the [calculated workbook](../outputs/calculated.xlsx). Open it with `data_only=True` and check the saved value.

Run `officeagent doctor --json`. If calculation is unavailable, upgrade to a compatible engine or use the [optional in-memory calculation](#calculate-in-memory-with-the-formulas-package).

## Save calculated values with the native evaluator

Use `officeagent` 0.2+ with `officeagent-engine` 1.5.0 or later for the same local evaluator as .NET. Run `officeagent doctor --json` and check that `calculation` is true. Earlier engines can still use the separate in-memory example below.

```python
import officeagent
from openpyxl import load_workbook

if hasattr(officeagent.Document, "calculate") and officeagent.default_client().capabilities().get("formulaCalculation"):
    with officeagent.open("pricing-model.xlsx") as book:
        book.set_cell("Pricing", "B2", 15)
        book.set_cell("Pricing", "C6", "Discount 10%")
        book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
        preview = book.preview()
        if not preview["isValid"]:
            raise ValueError(preview["errors"])
        calculation = book.calculate()
        if not calculation.complete:
            raise ValueError(calculation.reason, calculation.circular_reference,
                             calculation.errors, calculation.skipped)
        book.save_as("calculated.xlsx")
    saved = load_workbook("calculated.xlsx", data_only=True, read_only=True)
    try:
        total = saved["Pricing"]["D8"].value
        if total != 21438:
            raise ValueError(f"Unexpected saved total: {total}")
        print("Saved D8", total)
    finally:
        saved.close()
else:
    print("Native calculation unavailable. Use the in-memory example below.")
```

Calculation applies queued edits in memory. An incomplete report can leave stale values in skipped cells. If you edit more cells, calculate again before saving.

## Calculate in memory with the formulas package

This alternative evaluates the trusted sample with the separate `formulas` package. It leaves the workbook's saved cache unchanged.

Run `python -m pip install officeagent openpyxl formulas==1.3.4` and download [pricing-model.xlsx](../samples/pricing-model.xlsx). Use only this trusted sample for the calculation. Check the model and any external references before evaluating other workbooks.

```python
import formulas
import officeagent
from openpyxl import load_workbook

with officeagent.open("pricing-model.xlsx") as book:
    book.set_cell("Pricing", "B2", 15)
    book.set_cell("Pricing", "C6", "Discount 10%")
    book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
    preview = book.preview()
    if not preview["isValid"]:
        raise ValueError(preview["errors"])
    book.save_as("forecast.xlsx")

cached = load_workbook("forecast.xlsx", data_only=True, read_only=True)
try:
    print("Stored D8", cached["Pricing"]["D8"].value)
finally:
    cached.close()

values = formulas.ExcelModel().loads("forecast.xlsx").finish().calculate()
total = values["'[forecast.xlsx]PRICING'!D8"].value[0, 0]
if total != 21438:
    raise ValueError(f"Unexpected result for the sample model: {total}")
print("Calculated D8", total)
```

## Check the in-memory result

[Download the fallback workbook with stale cached values](../outputs/forecast.xlsx). The stored D8 can still be 18,870. The new subtotal of 19,850 less 10% discount, plus 20% tax, gives **21,438**. No updated cache is saved by this calculation. A downstream reader using `data_only=True` still needs a recalculated file.

## When you need the values saved

Use [native Python calculation](#save-calculated-values-with-the-native-evaluator) to save the calculated workbook. The [OfficeAgent .NET evaluator](https://ilia-sokolov.github.io/OfficeAgent.NET/excel/#formula-calculation) or an MCP connection configured with `CalculateFormulas` can write the calculated results during an edit. Require a calculation report and check errors and skipped cells before relying on it. If the evaluator cannot cover your functions, recalculate and save in Excel. Check external links and macros separately.

[Inspect the expression and number format](excel-formulas.md) · [Check the original pricing model](../excel.md)
