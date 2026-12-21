# Read an Excel formula and its last saved value in Python

A formula, its cached value and a fresh calculation are three different things. Use two read-only views when deciding whether a workbook can supply numbers for a report.

Run `python -m pip install openpyxl` and download [pricing-model.xlsx](../samples/pricing-model.xlsx). The script prints three rows. Repeat with [the edited copy](../outputs/forecast.xlsx) to see how a changed input can leave the same total on disk.

```python
from openpyxl import load_workbook

def read_cell(path, address, cached):
    book = load_workbook(path, data_only=cached, read_only=True)
    try:
        return book["Pricing"][address].value
    finally:
        book.close()

path = "pricing-model.xlsx"
for address in ("B2", "D6", "D8"):
    print(address, read_cell(path, address, False), read_cell(path, address, True))
```

## Check the result

For D8 the original file contains `=D5+D6+D7` and 18,870. In the edited sample, B2 changes from 12 to 15 and the D6 expression changes. A missing value means there is no usable cached number. A present value cannot establish when it was calculated. [Compute a fresh total and check it independently](excel-calculation.md).
