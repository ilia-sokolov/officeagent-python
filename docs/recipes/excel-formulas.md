# Update Excel cells and formulas with Python

Change an input and the discount calculation without rewriting the sheet.

Install with `python -m pip install officeagent`. Download into an empty working directory [pricing-model.xlsx](../samples/pricing-model.xlsx).

```python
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
```

## Calculate Excel formulas

The Python API writes formulas and requests recalculation when Excel opens the file. For server-side calculation, the optional [.NET formula evaluator](https://ilia-sokolov.github.io/OfficeAgent.NET/excel/#formula-calculation) and MCP connections with `CalculateFormulas` can calculate supported formulas. Inspect the calculation report for errors and skipped cells before using totals. Recalculate in Excel when coverage is incomplete.

## Check the result

Check the style and formula in D6 and recalculate before using the result. The library does not evaluate formulas. [See the expected totals and cached values](../excel.md).
