# officeagent

[![PyPI](https://img.shields.io/pypi/v/officeagent)](https://pypi.org/project/officeagent/)
[![Python](https://img.shields.io/pypi/pyversions/officeagent)](https://pypi.org/project/officeagent/)
[![ci](https://github.com/ilia-sokolov/officeagent-python/actions/workflows/ci.yml/badge.svg)](https://github.com/ilia-sokolov/officeagent-python/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)
[![Open in Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/ilia-sokolov/officeagent-python/blob/main/notebooks/fill-your-template.ipynb)

Edit existing Word, PowerPoint and Excel files from Python with one API: preview every change,
apply it safely, and get a verified result.

```bash
pip install officeagent
```

Start from the documents your organisation already has: a Word template, a deck on the company
master, a financial model. officeagent changes only what you ask for, shows every change before
it writes, and keeps the styles, numbering, comments, tracked changes, charts and formulas that
were already there. No .NET and no Office are needed.

Try it in your browser first: the [fill-your-template notebook](https://colab.research.google.com/github/ilia-sokolov/officeagent-python/blob/main/notebooks/fill-your-template.ipynb) opens in Google Colab,
lets you upload your own Word or PowerPoint template, shows its fields, fills them and gives you
the file back.

## What it does

- **Fill your company's Word templates**, one file or a whole batch: content controls,
  bookmarks and repeating table rows. A batch is checked before anything is written and is all
  or nothing.
- **Revise contracts and reports with tracked changes and comments** under a named author, so
  reviewers accept or reject each edit in Word.
- **Update PowerPoint decks on their own template**: fill named shapes and tables and replace
  the data of native charts, which keep their type, colours and layout.
- **Change Excel inputs and formulas** without losing cell styles; the workbook recalculates
  when it is opened.
- **Preview before writing**: every edit reports what it would change, and an edit a format
  cannot make is refused before anything changes.
- **Save safely**: a save refuses a file that changed since it was opened, never leaves a half
  written file, and an interrupted save can be settled afterwards.
- **Refresh reports and compare drafts**: update a Word or PowerPoint report from a workbook,
  and compare or merge Word documents.
- **Command line**: an `officeagent` command with JSON output and exit codes, for scripts and
  for AI agents that run shell commands.

It runs on Windows, macOS and Linux, x64 and Arm64. pip installs the OfficeAgent engine, a
self-contained executable, from the `officeagent-engine` wheel for your platform.

## Quick start

Fill a Word template whose content controls or bookmarks are named fields:

```python
import officeagent

with officeagent.open("quote-template.docx") as doc:
    print([slot["tag"] for slot in doc.slots])   # ['CustomerName', ...]
    doc.fill("CustomerName", "Northwind Traders")
    doc.save_as("northwind-quote.docx")
```

Review a contract with tracked changes and a comment, and check the changes before saving:

```python
with officeagent.open("supplier-agreement.docx", track_changes=True, author="Legal review") as doc:
    doc.replace("capped at the fees paid", "capped at twice the fees paid")
    doc.comment("total liability", "Agreed with the supplier on the 3 March call")
    for change in doc.preview()["changes"]:      # nothing is written yet
        print(change["verb"], change["before"], "->", change["after"])
    doc.save()                                   # refused if the file changed since it was opened
```

Each edit is matched against the document as it was opened, so a later edit in the same batch
cannot target text an earlier one adds. The replacement is a tracked change by "Legal review";
the existing comments, styles and numbering are kept.

## Guides

Step-by-step examples, each runnable as it is against a sample file:

- [Tracked changes in Word](https://github.com/ilia-sokolov/officeagent-python/blob/main/docs/word-tracked-changes.md): revise a contract as a redline,
  comment and reply, and turn two plain drafts into tracked changes.
- [Fill a Word template](https://github.com/ilia-sokolov/officeagent-python/blob/main/docs/word-templates.md): one document, or a batch from a CSV file.
- [Update a PowerPoint deck](https://github.com/ilia-sokolov/officeagent-python/blob/main/docs/powerpoint.md): named shapes, text and chart data.
- [Update an Excel workbook](https://github.com/ilia-sokolov/officeagent-python/blob/main/docs/excel.md): inputs and formulas, keeping the formatting.
- [LangChain agent with approval](https://github.com/ilia-sokolov/officeagent-python/blob/main/docs/langchain.md): a person sees the preview of every change
  before it is saved.

## When to use it

Use officeagent when the file already exists and must come back intact: someone else's
template, a contract under review, a deck on the corporate master, a model with formulas. It is
built for code and AI agents that edit real business documents and have to show what they will
change before they change it.

## From an AI agent

An agent that writes and runs Python can call the library directly: read the document's
fields and text, stage edits, show the user what `preview()` reports, then save. Errors are
typed and say what to fix, for example the exact text that was not found, so the agent can
correct its next call instead of guessing. The [LangChain guide](https://github.com/ilia-sokolov/officeagent-python/blob/main/docs/langchain.md) shows the pattern with a human approval step.
Agents that only run shell commands can use the
`officeagent` command with `--json`. If your agent host speaks MCP, use the
[OfficeAgent MCP server](https://github.com/ilia-sokolov/OfficeAgent.NET) (`uvx officeagent-mcp --stdio`)
instead; it runs on the same engine.

## Each format

| Job | Word | PowerPoint | Excel |
| --- | --- | --- | --- |
| Find text | Yes | Yes | Yes, displayed or raw cell values |
| Change text | Yes, tracked or direct | Yes, direct only | `set_cell` value or formula |
| Fill named fields | Content controls, bookmarks | Shape names | No |
| Tables | Fill, insert and remove rows and columns, merge cells | Fill, insert and remove rows and columns | Append rows to an Excel table (none with a totals row) |
| Charts | No | Insert, update, replace data | No |
| Comments | Add, reply, resolve | Add, resolve | Legacy cell notes, add and remove |
| Tracked changes | Yes | Refused | Refused |
| Template batch with preflight | Yes, scalar slots and repeating rows | Scalar slots only | No |
| Refresh from a workbook | Content controls, tables | Text boxes, tables, charts | The data source |
| Compare and merge | Yes | No | No |

An edit a format does not support is refused with a `ValidationError` before anything changes.

### Word: fill a template for many customers

```python
template = "quote-template.docx"
rows = officeagent.discover_template(template)["repeatingRows"][0]

def quote(customer, lines):
    return {
        "outputName": f"{customer}.docx",
        "binding": {
            "values": {"CustomerName": customer},
            "repeatingTables": [{
                "tablePath": rows["tablePath"],
                "templateRowIndex": rows["templateRowIndex"],
                "records": lines,
            }],
        },
    }

officeagent.populate(template, [
    quote("Acme", [{"Description": "Consulting", "Quantity": "2", "Price": "1200.00"}]),
    quote("Contoso", [{"Description": "Support", "Quantity": "1", "Price": "300.00"}]),
], "quotes")
```

The batch is all or nothing. If one item is invalid, for example a missing `CustomerName`,
`populate` raises `ValidationError` listing every problem by output name, and no file is
written. Fix or drop those items and submit the batch again.

### PowerPoint: fill a deck and update a chart

```python
with officeagent.open("quarterly.pptx") as deck:
    deck.fill("ClientName", "Contoso Ltd")
    chart = next(node for node in deck.nodes if node["kind"] == "chart")
    deck.set_chart_data(chart["path"], ["Q1", "Q2", "Q3"], {"Revenue": [10.5, 12.0, 14.25]})
    deck.save_as("quarterly-contoso.pptx")
```

The chart keeps its type, colours and layout; only its data changes.

### Excel: change inputs, keep the formulas

```python
with officeagent.open("model.xlsx") as book:
    book.set_cell("Inputs", "B2", 25)
    book.set_cell("Inputs", "B3", formula="B2*1.2")
    book.save()
```

Cell styles are kept, and the workbook is marked to recalculate when it is opened, so formulas
that read the changed cells show new results in Excel.

## Saving safely

- `save()` refuses with `VersionConflictError` if the file changed on disk since it was opened,
  and leaves that file as it is. Save to another path with `save_as()` instead.
- `save_as(path)` refuses with `AlreadyExistsError` if `path` exists, unless `overwrite=True`.
- A file is never left half written: the engine writes a temporary file beside it and renames
  it into place.
- If the engine stops during a save (killed, or the machine went down), the call raises
  `WriteOutcomeUnknownError`. `officeagent.reconcile(error)` hashes the file and returns
  `"committed"`, `"not_written"` or `"changed"` (something else wrote it meanwhile).

## Errors

Every exception derives from `OfficeAgentError` and carries the engine's wire code in `code`.

| Exception | When |
| --- | --- |
| `ValidationError` | The engine refused an edit or batch. `errors` lists every problem; nothing changed. |
| `TargetNotFoundError` | The text or field to change is not in the document |
| `AmbiguousTargetError` | The text was found more than once. Pass `match=` an index, or `"all"`. |
| `UnsupportedFileError` | Encrypted, macro-enabled, damaged, or not a Word, PowerPoint or Excel file |
| `VersionConflictError`, `AlreadyExistsError` | A save that would overwrite something it should not |
| `WriteOutcomeUnknownError` | The engine stopped during a write; see above |
| `EngineError`, `EngineVersionMismatch` | The engine is missing, stopped, or speaks a contract this version does not accept |

## Command line

Installing the package also installs an `officeagent` command (or run `python -m officeagent`):

```bash
officeagent replace agreement.docx "twelve months" "twenty-four months" --all --track -o agreement-v2.docx
officeagent fill letter.dotx --set ClientName="Northwind" -o letter.docx
officeagent preview deck.pptx plan.json
```

Writing needs `-o OUT` or `--in-place`, `--dry-run` writes nothing, and `--json` prints one JSON
object. The exit code says what happened: 0 done, 1 refused, 2 usage, 3 unreadable, 4 failed,
5 outcome unknown. `officeagent --help` lists the commands; the
[command line reference](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/cli.md)
describes each.

## Engines and versions

`officeagent` talks to the engine over a line protocol on stdin and stdout
([library bridge](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/library-bridge.md)).
Each release is generated from one version of the engine's library contract and accepts any
`officeagent-engine` release that speaks it, so it installs beside `officeagent-mcp`, which pins
one exact engine version. Upgrading `officeagent-mcp` upgrades the engine both use. If the two
packages ever need engines that are not compatible, `pip check` names the conflict and
`officeagent` refuses to start the engine with `EngineVersionMismatch`, naming the versions it
needs.

Set `OFFICEAGENT_ENGINE` to an engine executable to use it instead of the installed one.

A `Client` owns one engine process and runs one call at a time. The module-level functions
share one client; create your own `Client()` per thread for parallel work.

## License

MIT
