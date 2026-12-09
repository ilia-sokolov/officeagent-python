# officeagent

Edit existing Word, PowerPoint and Excel files from Python with one API: preview every change,
apply it safely, and get a verified result.

```bash
pip install officeagent
```

No .NET and no Office are needed. The work is done by the OfficeAgent engine, a self-contained
executable that pip installs from the `officeagent-engine` wheel for your platform (Windows,
Linux and macOS, x64 and Arm64).

```python
import officeagent

with officeagent.open("contract.docx", track_changes=True, author="Legal bot") as doc:
    doc.replace("within thirty days", "within forty-five days")
    report = doc.preview()          # what would change; nothing is changed yet
    doc.save()                      # refused if contract.docx changed since it was opened
```

The edit is a tracked change by "Legal bot". Comments, styles, numbering and the rest of the
document are kept.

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
officeagent replace contract.docx "30 days" "45 days" --all --track -o contract-v2.docx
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
