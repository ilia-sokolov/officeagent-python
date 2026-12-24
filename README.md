# OfficeAgent for Python

**Edit Office documents where they live. Built for AI agents.**

OfficeAgent is an open-source Python library for editing existing Word, PowerPoint and Excel files.
Redline one clause while keeping the earlier review, refresh an editable chart on the original slide layout
or change a discount and check the new total. Preview the edits before saving.

| Task | How to do it |
| --- | --- |
| Edit in place or save a copy | Open a local path in Python and use `save()` or `save_as()`. Python also accepts bytes. For SharePoint, Google Drive and iManage Work, use a configured [.NET or MCP connection](https://ilia-sokolov.github.io/OfficeAgent.NET/document-providers/). |
| Calculate Excel formulas | [Recalculate a forecast](https://ilia-sokolov.github.io/officeagent-python/recipes/excel-calculation/) and check the saved total. Use `officeagent` 0.2+ with `officeagent-engine` 1.5.0 or later. Check `officeagent doctor --json` for calculation support. Use Excel for unsupported functions. |
| Render pages and slides | Use [OfficeAgent MCP 1.5 render tools](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/#render-tools-for-agents) with a configured backend or the [.NET renderer](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/). Python’s `preview()` checks the edit plan. Inspect the PNGs for layout and use Office when exact pagination matters. |

[Documentation](https://ilia-sokolov.github.io/officeagent-python/) · [OfficeAgent hub](https://ilia-sokolov.github.io/OfficeAgent.NET/) · [Coding agents](https://ilia-sokolov.github.io/officeagent-python/agents/) · [Python API](https://ilia-sokolov.github.io/officeagent-python/reference/python/) · [PyPI](https://pypi.org/project/officeagent/) · [Try a template in Colab](https://colab.research.google.com/github/ilia-sokolov/officeagent-python/blob/main/notebooks/fill-your-template.ipynb)

## Choose by task

| Task | Python | .NET | MCP |
| --- | --- | --- | --- |
| Edit existing DOCX, PPTX and XLSX files | Yes | Yes | Yes |
| Track Word changes and keep comments | Yes | Yes | Yes |
| Refresh an editable PowerPoint chart | Yes | Yes | Yes |
| Calculate supported Excel formulas | `book.calculate()` | `OfficeAgent.Excel.Calculation` | `CalculateFormulas` on the connection |
| Preview changes before saving | `preview()` | Dry run | `preview_plan` on Full or Edit |
| Inspect page or slide images | Use MCP or .NET | `OfficeAgent.Rendering` | Configured render tools |
| Edit in SharePoint, Google Drive or iManage Work | Use MCP or .NET | Document provider | Configured connection |
| Save to the original local file | `save()` | Replace | Replace on a folder connection |

For Python calculation use `officeagent` 0.2+ with `officeagent-engine` 1.5+ and check `officeagent doctor --json`. Review skipped formulas and errors before using totals. Rendering needs a backend. Check exact layout in Office. Managed files require an authorised connection.

[Review both slide images](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/) · [Try a managed edit on SharePoint](https://ilia-sokolov.github.io/OfficeAgent.NET/managed-edit/) · [Download the calculated workbook](https://ilia-sokolov.github.io/officeagent-python/outputs/calculated.xlsx)

## Install for Claude Code or Codex

Install `officeagent` in the Python environment your agent uses. Choose one GitHub marketplace below. No repository checkout is needed.

**Claude Code**

```sh
python -m pip install officeagent
claude plugin marketplace add ilia-sokolov/officeagent-python
claude plugin install officeagent-python@officeagent-python
```

**Codex**

```sh
python -m pip install officeagent
codex plugin marketplace add ilia-sokolov/officeagent-python
codex plugin add officeagent-skills@officeagent
```

Start a new session with a copy of the [sample agreement](https://ilia-sokolov.github.io/officeagent-python/samples/services-agreement.docx). Try this request.

> Preview a tracked change from “thirty days” to “forty-five days” in services-agreement.docx as Legal review. Leave earlier revisions and comments intact. Do not save.

Look for one replacement attributed to Legal review. [Check the installation or update skills](https://ilia-sokolov.github.io/officeagent-python/skills/) · [Run a Python or C# example](https://github.com/ilia-sokolov/officeagent-examples)

## Try a Word redline

A client asks for 45 days to pay. The contract already has a proposed interest rate change and a question
about liability. Change the payment period and add a comment while keeping the earlier review.

![Clause 3 in Word with the new payment period and the earlier interest rate change](https://ilia-sokolov.github.io/officeagent-python/images/payment.png)

[Original DOCX](https://ilia-sokolov.github.io/officeagent-python/samples/services-agreement.docx) · [Reviewed DOCX](https://ilia-sokolov.github.io/officeagent-python/outputs/reviewed.docx) · [Python script](https://ilia-sokolov.github.io/officeagent-python/examples/redline.py)

Use Python 3.10+ in an empty folder. pip installs the local engine for Windows, Linux or macOS
(x64 or Arm64). No Office, separate .NET installation, model or MCP server is needed.

```bash
python -m pip install officeagent
```

```python
from urllib.request import urlopen
import officeagent

url = "https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/samples/services-agreement.docx"
with urlopen(url, timeout=30) as response:
    contract = response.read()

with officeagent.open(contract, name="contract.docx", track_changes=True, author="Legal review") as doc:
    doc.replace("thirty days", "forty-five days")
    doc.comment("each undisputed invoice", "Can we agree on 45 days?", author="Legal review")
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    for change in report["changes"]:
        print(change["verb"], change["context"], "->", change["after"])
    doc.save_as("reviewed.docx")
```

Open `reviewed.docx` in Word and select **Review > All Markup**. In clause 3, **Legal review**
changes **thirty days** to **forty-five days**. The earlier interest rate revision is still
pending. For your own document, skip the download and pass its path to `officeagent.open`.
Use `doc.find("days")` to inspect candidate passages. Choose a fresh output name on each run.

## Try the command line

With `officeagent` 0.2 or later, run `officeagent doctor --json` to check the engine and `officeagent examples --task tracked-changes` for a local example. Use `officeagent capabilities --json` to see supported operations. Native Excel calculation requires a calculation-enabled engine with bridge 0.2. Older engines still support ordinary edits.

[Task commands](https://ilia-sokolov.github.io/officeagent-python/cli/) · [Five Colab notebooks](https://ilia-sokolov.github.io/officeagent-python/notebooks/)

## Choose a task

[Run a Python recipe](https://ilia-sokolov.github.io/officeagent-python/recipes/) · [Use python-docx, docxtpl, openpyxl, python-pptx or pandas](https://ilia-sokolov.github.io/officeagent-python/choosing/#combine-python-libraries) · [Claude Code workflows](https://ilia-sokolov.github.io/officeagent-python/skills/#install-with-claude-code)

| Goal | Start with | Example |
| --- | --- | --- |
| Review a contract | `track_changes=True`, `replace`, `comment` | [Word revisions and replies](https://ilia-sokolov.github.io/officeagent-python/word-tracked-changes/) |
| Compare two clean drafts | `compare`, `isComplete`, `diagnostics` | [Create a DOCX redline](https://ilia-sokolov.github.io/officeagent-python/recipes/compare-docx/) |
| Generate quotations from CSV | `discover_template`, `preview_batch`, `populate` | [Word templates and repeating rows](https://ilia-sokolov.github.io/officeagent-python/word-templates/) |
| Update a quarterly deck | `fill`, `set_chart_data` | [PowerPoint before and after](https://ilia-sokolov.github.io/officeagent-python/powerpoint/) |
| Change inputs and calculate a forecast | `set_cell`, then `calculate` on a compatible engine | [Check Excel formulas and saved totals](https://ilia-sokolov.github.io/officeagent-python/recipes/excel-calculation/) |
| Review proposed AI edits | `preview`, `save_as` | [LangChain with approval](https://ilia-sokolov.github.io/officeagent-python/langchain/) |

[pandas and OpenAI examples](https://ilia-sokolov.github.io/officeagent-python/integrations/) · [Compare Python libraries](https://ilia-sokolov.github.io/officeagent-python/choosing/) · [All recipes](https://ilia-sokolov.github.io/officeagent-python/recipes/) · [Operation dictionaries](https://ilia-sokolov.github.io/officeagent-python/reference/operations/)

## Working with an agent

**Claude Code** users can [install the Python plugin](https://ilia-sokolov.github.io/officeagent-python/skills/#install-with-claude-code) to preview a contract edit, check spreadsheet inputs or refresh a deck. It includes local scripts and sample documents.

**Codex** users can install all eight workflows and a guide that selects the right one. Use the Python 3.10+ environment where Codex will run the scripts.

```sh
python -m pip install officeagent
codex plugin marketplace add ilia-sokolov/officeagent-python
codex plugin add officeagent-skills@officeagent
```

Start a new session and try the [sample preview](https://ilia-sokolov.github.io/officeagent-python/skills/#try-a-preview). The [Codex setup guide](https://ilia-sokolov.github.io/officeagent-python/skills/#install-with-codex) covers checks, updates and removal.

For **one project**, install a [task skill](https://ilia-sokolov.github.io/officeagent-python/skills/) for Word redlines, comparisons, comment replies, template fills, CSV batches, Excel cells, PowerPoint charts or Excel-to-PowerPoint updates. Each includes a preview script, sample input and expected output. For example, from a project with Node.js available, run

```sh
npx skills add ilia-sokolov/officeagent-python --skill docx-tracked-changes --project
```

For an MCP session, see the [VS Code and Cursor setup](https://ilia-sokolov.github.io/OfficeAgent.NET/editors/).

A coding agent can use the same Python directly. Give it a file, an exact change and a way to verify the result.

> Use the Python package `officeagent` on services-agreement.docx. Change the payment term from thirty to
> forty-five days as a tracked revision by Legal review. Show me the preview and wait for approval.
> Save a new reviewed.docx, then reopen it and confirm the earlier revisions and comment remain.

See the [agent guide](https://ilia-sokolov.github.io/officeagent-python/agents/) for ambiguous targets and approval checks.
Shell users can use `officeagent --help`. Hosts that require MCP can use
[OfficeAgent MCP](https://github.com/ilia-sokolov/OfficeAgent.NET) with `uvx officeagent-mcp --stdio`.

## Each format

| Job | Word | PowerPoint | Excel |
| --- | --- | --- | --- |
| Find text | Yes | Yes | Yes, displayed or raw cell values |
| Change text | Yes, tracked or direct | Yes, direct only | `set_cell` value or formula |
| Fill named fields | Content controls, bookmarks | Shape names | No |
| Tables | Fill, insert and remove rows and columns, merge cells | Fill, insert and remove rows and columns | Append rows to an Excel table (none with a totals row) |
| Calculate formulas | No | No | Supported functions with `book.calculate()` |
| Charts | No | Insert, update, replace data | No |
| Comments | Add, reply, resolve | Add, resolve | Legacy cell notes, add and remove |
| Tracked changes | Yes | Refused | Refused |
| Template batch with preflight | Yes, scalar slots and repeating rows | Scalar slots only | No |
| Refresh from a workbook | Content controls, tables | Text boxes, tables, charts | The data source |
| Compare and merge | Yes | No | No |

An edit a format does not support is refused with a `ValidationError` before anything changes.

## Saving safely

- `save()` refuses with `VersionConflictError` if the current file changed on disk since opening or saving,
  and leaves that file as it is. Reopen it and review the edits again.
- `save_as(path)` refuses with `AlreadyExistsError` if `path` exists, unless `overwrite=True`.
- The engine writes a temporary file beside the destination and renames it into place.
- If the engine stops during a save (killed, or the machine went down), the call raises
  `WriteOutcomeUnknownError`. `officeagent.reconcile(error)` hashes the file and returns
  `"committed"`, `"not_written"` or `"changed"` (something else wrote it meanwhile).

## Errors

Engine refusals carry a wire code in `OfficeAgentError.code`. Invalid local arguments can raise `ValueError`.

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

The engine's edit commands require `-o OUT` or `--in-place`. The new redline, JSON fill, chart and calculation shortcuts preview by default and accept only fresh output names. Use `--json` for structured results. See the [workflow commands](https://ilia-sokolov.github.io/officeagent-python/cli/) and [engine CLI](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/cli.md).

## Engines and versions

`officeagent` talks to the engine over a line protocol on stdin and stdout
([library bridge](https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/library-bridge.md)).
Version 0.2 supports both the original bridge 0.1 and calculation-enabled bridge 0.2
in `officeagent-engine`, so it installs beside `officeagent-mcp`, which pins
one exact engine version. Upgrading `officeagent-mcp` upgrades the engine both use. If the two
packages ever need engines that are not compatible, `pip check` names the conflict and
`officeagent` refuses to start the engine with `EngineVersionMismatch`, naming the versions it
needs.

Set `OFFICEAGENT_ENGINE` to an engine executable to use it instead of the installed one.

A `Client` owns one engine process and runs one call at a time. The module-level functions
share one client; create your own `Client()` per thread for parallel work.

## License

MIT
