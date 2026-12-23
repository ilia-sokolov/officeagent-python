# Recalculate Excel formulas in Python without opening Excel

An edited spreadsheet can still show the previous total. This example calculates a fresh value in memory with the separate `formulas` package. OfficeAgent writes the workbook and openpyxl reads its saved cache. Neither step evaluates the formula.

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

## Check the result

[Download the edited file](../outputs/forecast.xlsx). The stored D8 can still be 18,870. The new subtotal of 19,850 less 10% discount, plus 20% tax, gives **21,438**. No updated cache is saved by this calculation. A downstream reader using `data_only=True` still needs a recalculated file.

## Save calculated values with the native evaluator

With officeagent 0.2 and a calculation-enabled engine, use the same local evaluator as .NET. Run `officeagent doctor --json` and check that `calculation` is true. Earlier engines can still use the separate in-memory example above.

```python
if hasattr(officeagent.Document, "calculate") and officeagent.default_client().capabilities().get("formulaCalculation"):
    with officeagent.open("pricing-model.xlsx") as book:
        book.set_cell("Pricing", "B2", 15)
        book.set_cell("Pricing", "C6", "Discount 10%")
        book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
        calculation = book.calculate()
        if not calculation.complete:
            raise ValueError(calculation.reason, calculation.circular_reference,
                             calculation.errors, calculation.skipped)
        book.save_as("calculated.xlsx")
    saved = load_workbook("calculated.xlsx", data_only=True, read_only=True)
    try:
        assert saved["Pricing"]["D8"].value == 21438
    finally:
        saved.close()
```

Calculation applies queued edits in memory. An incomplete report can leave stale values in skipped cells. If you edit more cells, calculate again before saving.

## When you need the values saved

For supported formulas, the [OfficeAgent .NET evaluator](https://ilia-sokolov.github.io/OfficeAgent.NET/excel/#formula-calculation) or an MCP connection configured with `CalculateFormulas` can write the calculated results during an edit. Require a calculation report and check errors and skipped cells before relying on it. If the evaluator cannot cover your functions, recalculate and save in Excel. This example establishes no parity for VBA, external links or arbitrary models.

[Inspect the expression and number format](excel-formulas.md) · [Check the original pricing model](../excel.md)
