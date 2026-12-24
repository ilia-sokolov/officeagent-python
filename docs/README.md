# Edit Office documents where they live.

**Built for AI agents.** Use the open-source OfficeAgent Python library to edit existing Word, PowerPoint and Excel files locally. Preview a change, save it and check the result without Microsoft Office installed.

[Redline a contract](recipes/tracked-changes.md) · [Refresh a PowerPoint chart](powerpoint.md) · [Calculate Excel formulas](recipes/excel-calculation.md) · [Render pages with MCP](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/#render-tools-for-agents)

## Keep the review history in Word

A client asks for 45 days to pay. The contract already has a proposed interest rate change and a question
about liability. With OfficeAgent, you can change the payment period and add a question while keeping the earlier review in Word.

![Word showing the marked payment period and comments from two reviewers](images/payment.png)

[Run the first example](recipes/tracked-changes.md) · [Open the result in Word](outputs/reviewed.docx)

[Open a Colab notebook](notebooks.md) · [Try the CLI](cli.md) · [Browse runnable tasks](recipes/README.md) · [Combine Python libraries](choosing.md#combine-python-libraries) · [Install for Claude Code](skills.md#install-with-claude-code)

[Install the Codex plugin](skills.md#install-with-codex) for all eight workflows or [choose one agent skill](skills.md#install-for-one-project) for your project.

## Choose the right interface

| Task | How to do it |
| --- | --- |
| Edit in place or save a copy | Open a local path in Python and use `save()` or `save_as()`. Python also accepts bytes. For SharePoint, Google Drive and iManage Work, use a configured [.NET or MCP connection](https://ilia-sokolov.github.io/OfficeAgent.NET/document-providers/). |
| Calculate Excel formulas | [Recalculate a forecast](recipes/excel-calculation.md) and check the saved total. Use `officeagent` 0.2+ with `officeagent-engine` 1.5.0 or later. Check `officeagent doctor --json` for calculation support. Use Excel for unsupported functions. |
| Render pages and slides | Use [OfficeAgent MCP 1.5 render tools](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/#render-tools-for-agents) with a configured backend or the [.NET renderer](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/). Python’s `preview()` checks the edit plan. Inspect the PNGs for layout and use Office when exact pagination matters. |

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
| Change a pricing model | [Excel inputs, formulas and recalculation](excel.md) | [Original](samples/pricing-model.xlsx) · [Edited](outputs/pricing-model-v2.xlsx) |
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
