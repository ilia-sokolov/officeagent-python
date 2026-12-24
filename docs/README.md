# Edit Office documents where they live.

**Built for AI agents.** Use the open-source OfficeAgent Python library to edit existing Word, PowerPoint and Excel files locally. Preview a change, save it and check the result without Microsoft Office installed.

[Redline a contract](recipes/tracked-changes.md) · [Refresh a PowerPoint chart](powerpoint.md) · [Calculate Excel formulas](recipes/excel-calculation.md) · [Render pages with MCP](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/#render-tools-for-agents)

## Try a sample and check the result

<div class="grid cards" markdown>

-   **[Word · Redline a contract](recipes/tracked-changes.md)**

    Change 30 days to 45. Check that the earlier interest revision and liability comment survive.

    [Original DOCX](samples/services-agreement.docx) · [Reviewed DOCX](outputs/reviewed.docx)

-   **[PowerPoint · Refresh a chart](recipes/powerpoint-chart.md)**

    Add Q4 revenue of 52.5 against a target of 52. Inspect slide 3 and the embedded data.

    [Original PPTX](samples/quarterly-review.pptx) · [Review the slide](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/)

-   **[Excel · Recalculate a forecast](recipes/excel-calculation.md)**

    Change consulting days and the discount. Verify the saved total moves from 18,870 to 21,438.

    [Original XLSX](samples/pricing-model.xlsx) · [Calculated XLSX](outputs/calculated.xlsx)

</div>

[Open a Colab notebook](notebooks.md) · [Try the CLI](cli.md) · [Browse runnable tasks](recipes/README.md) · [Combine Python libraries](choosing.md#combine-python-libraries) · [Install for Claude Code](skills.md#install-with-claude-code) · [Install for Codex](skills.md#install-with-codex)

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

[Try a managed edit on SharePoint](https://ilia-sokolov.github.io/OfficeAgent.NET/managed-edit/) · [Inspect original and proposed slide images](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/)

## See the payment change in Word

The client wants 45 days to pay. The document already includes a proposed interest rate change and a question about liability. Open the reviewed copy to accept or reject the new payment revision independently.

![Word showing the marked payment period and comments from two reviewers](images/payment.png)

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

## Start with your task

| What you need | Follow the full example | Inspect the files |
| --- | --- | --- |
| Review a contract | [Word tracked changes, comments and revisions](word-tracked-changes.md) | [Original](samples/services-agreement.docx) · [Full review](outputs/services-agreement-reviewed.docx) |
| Create quotes from CSV | [Fill Word templates and repeating rows](word-templates.md) | [Template](samples/quote-template.docx) · [CSV](samples/quotes.csv) · [Quote](outputs/Q-2026-0143.docx) |
| Update a sales presentation | [PowerPoint charts, text and slides](powerpoint.md) | [Q3 deck](samples/quarterly-review.pptx) · [Q4 deck](outputs/quarterly-review-q4.pptx) |
| Change a pricing model | [Excel inputs, formulas and recalculation](excel.md) | [Original](samples/pricing-model.xlsx) · [Before calculation](outputs/pricing-model-v2.xlsx) · [Calculated example](outputs/calculated.xlsx) |
| Review AI edits before saving | [LangChain proposal and human approval](langchain.md) | [Sample contract](samples/services-agreement.docx) |

## Run locally or in a notebook

```bash
python -m pip install officeagent
```

Use Python 3.10+ on Windows, Linux or macOS (x64 or Arm64). pip installs a local engine.
The Python examples run without Microsoft Office, a separate .NET installation or an AI service.
Only the LangChain and OpenAI examples call a model. Run each guide in a fresh directory, top to bottom.
The download steps use public files and can replace same-named inputs.

Prefer a browser? [Try a template in Colab](https://colab.research.google.com/github/ilia-sokolov/officeagent-python/blob/main/notebooks/fill-your-template.ipynb).
Colab runs remotely. Use the public sample there, or run Python locally for private files.

## Explore the library

- **Working with DataFrames or model output?** [Connect pandas and OpenAI](integrations.md).

- **Choosing a tool?** [Compare Python libraries](choosing.md) using the supplied files.
- **Working with a coding agent?** [Inspect, edit, verify and recover](agents.md).
- **Looking for a small script?** [Browse the standalone recipes](recipes/README.md).
- **Integrating into an application?** [Python signatures and errors](reference/python.md) · [Operation fields and formats](reference/operations.md).
