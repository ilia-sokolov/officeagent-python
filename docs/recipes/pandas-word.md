# Fill a Word quote from a pandas DataFrame

A sales export contains several quotes. Filter by one quote number and bind each product to a copy of the Word template row. Read display values as strings to keep prices such as `1,800.00` intact.

Run `python -m pip install officeagent pandas`. Download [quotes.csv](../samples/quotes.csv) and [quote-template.docx](../samples/quote-template.docx) into an empty folder.

```python
from pathlib import Path
import pandas as pd
import officeagent

data = pd.read_csv("quotes.csv", dtype=str, keep_default_na=False)
number = "Q-2026-0143"
quote = data.loc[data["QuoteNumber"] == number]
if quote.empty or quote["CustomerName"].nunique() != 1 or quote.eq("").any().any():
    raise ValueError("Check the quote number, buyer and line items")
lines = quote[["Description", "Quantity", "UnitPrice"]].to_dict("records")
source = "quote-template.docx"
row, = officeagent.discover_template(source)["repeatingRows"]
items = [{"outputName": "proposal.docx", "binding": {
    "values": {"QuoteNumber": number, "CustomerName": quote["CustomerName"].iloc[0],
               "QuoteDate": "14 December 2026", "ValidUntil": "13 January 2027"},
    "repeatingTables": [{"tablePath": row["tablePath"],
                         "templateRowIndex": row["templateRowIndex"], "records": lines}],
}}]
report = officeagent.preview_batch(source, items)
if not report["isValid"]:
    raise ValueError(report["items"], report["diagnostics"])
Path("out").mkdir()
officeagent.populate(source, items, "out", token=report["token"])
```

## Check the result

Compare [proposal.docx](../outputs/proposal.docx) with the two Contoso rows. Check both prices and confirm the Fabrikam order is absent. Use the same items and template for preview and population.

[Generate the complete batch](csv-to-word.md) · [Use a DataFrame for a PowerPoint chart](../integrations.md#build-a-powerpoint-chart-from-a-pandas-dataframe)
