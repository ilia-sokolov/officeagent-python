---
name: excel-to-powerpoint
description: Update a native PowerPoint chart from Excel workbook data in Python. Use to refresh a quarterly presentation from an XLSX sheet while retaining the existing PPTX slide layout.
---

# Refresh a PowerPoint chart from Excel

Use this skill with authorised local files and Python 3.10+ with the `officeagent` package. If setup is permitted, use `python -m pip install officeagent`. Keep managed documents on their authorised connection.

## Prepare and preview

Inspect the chart path in the deck and the sheet name and addresses in the workbook. Map category cells and an equal number of plain numeric cells per series. The helper rejects formula cells because a cached value can be stale. For calculated data, recalculate in Excel, check for errors and provide a verified values-only copy. The Python library does not evaluate formulas. Confirm the units and category order in the preview.

Use [the plan](assets/edits.json) as a model for your own JSON. Resolve [the script](scripts/edit.py) and sample paths relative to this skill and choose a new output in a writable workspace.

```sh
python scripts/edit.py assets/quarterly-review.pptx assets/results.xlsx refreshed.pptx assets/edits.json
```

Read the preview. Stop for preview-only requests. When authorised, repeat the same command with `--save` and the returned `previewKey`. A changed input, plan or destination requires a fresh preview. The key detects changes and grants no permission.

## Verify the result

The helper reopens each output and checks its hash. In PowerPoint, check the chart and its embedded workbook via Edit Data. In the example Q4 Revenue is 52.5 and Target is 52. Inspect slide layout. Neither source file should change.

[Example result](assets/expected.pptx) · [Error recovery](https://ilia-sokolov.github.io/officeagent-python/agents/#recover-without-guessing)
