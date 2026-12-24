# Preview Office edits from the command line

Install `python -m pip install officeagent` in a fresh Python 3.10+ environment. The workflow commands below require version 0.2 or later. Try them in a writable folder with local copies of the inputs.

## Discover the installed capabilities

```sh
officeagent doctor --json
officeagent capabilities --json
officeagent examples --task tracked-changes --json
officeagent ops changeText --json
```

Doctor checks the engine handshake and reports versions and native calculation availability. Capabilities returns the engine’s formats, operations, limits and evaluator details. Examples reads [the task catalog](recipes/tasks.json) bundled with the package without connecting to a service. Omit `--task` to list all tasks. Example scripts can require extra packages or access to the sample files.

## Redline a contract

Download [services-agreement.docx](samples/services-agreement.docx) and save this as `changes.json`.

```json
{"operations":[{"op":"changeText","target":{"find":"thirty days"},"with":"forty-five days"}]}
```

```sh
officeagent inspect services-agreement.docx --json
officeagent redline services-agreement.docx --plan changes.json --author "Legal review" --json
officeagent redline services-agreement.docx --plan changes.json --author "Legal review" -o reviewed.docx
```

Review the preview before the final command. Check the author and earlier markup in Word. The shortcut accepts only tracked text replacements. Use `preview` and `apply` for general plans. To compare two drafts download [ours](outputs/agreement-ours.docx) and [theirs](outputs/agreement-theirs.docx).

```sh
officeagent compare agreement-ours.docx agreement-theirs.docx --json
```

Require `isComplete` and a plan before using the [comparison result](recipes/compare-docx.md).

## Fill a template or update a chart

Use [quote-template.docx](samples/quote-template.docx) and `fields.json` containing `{"CustomerName":"Northwind Traders"}`. For [quarterly-review.pptx](samples/quarterly-review.pptx) save the following as `sales.csv`.

```csv
Quarter,Revenue,Target
Q1,41,40
Q2,44.5,45
Q3,47,50
Q4,52.5,52
```

```sh
officeagent fill quote-template.docx --data fields.json --json
officeagent update-chart quarterly-review.pptx --data sales.csv --json
```

Specify `--chart PATH` from the inspection when a deck has several charts. The first column holds categories. Every other column must contain finite numbers. Inspect both the chart and its embedded workbook after saving.

## Calculate supported Excel formulas

Try [pricing-model.xlsx](samples/pricing-model.xlsx) with a bridge 0.2 engine that reports `calculation: true`.

```sh
officeagent calculate pricing-model.xlsx --json
officeagent calculate pricing-model.xlsx -o calculated.xlsx --json
```

The CLI refuses to save incomplete results. Check the error details for skipped cells, formula errors or circular references. Earlier engines report `calculation-unavailable`. [Calculate in Python and verify the saved value](recipes/excel-calculation.md).

To compare a real change, [download the edited forecast with stale caches](outputs/forecast.xlsx). Run `officeagent calculate forecast.xlsx -o checked.xlsx --json` in a clean folder and check `Pricing!D8` in the saved workbook for **21,438**. See the [native example](recipes/excel-calculation.md) for the corresponding Python check. The original 0.2.0 wheel bundled the fallback download under `outputs`. Use the [current task index](recipes/tasks.json) for the separate native and fallback outputs.

## Output and errors

The four shortcuts above preview by default. Supply `-o` with a fresh name to save a copy. The `verified` field checks the saved file hash against the engine receipt. Inspect the content separately. Each invocation reads the current input again.

With `--json` read stdout on success and stderr on failure. Exit codes are 0 for success, 1 for refusal, 2 for invalid arguments or data, 3 for unreadable input, 4 for engine failure and 5 for uncertain output. Inspect the destination before retrying after code 5.
