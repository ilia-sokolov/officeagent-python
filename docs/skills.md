# Install OfficeAgent skills for Python

Give a coding agent a reusable workflow for an existing file. Each skill works independently and includes a Python script, a JSON edit plan, a sample document and an example result. The scripts use local files and need no model key or MCP server.

Install all eight workflows in [Claude Code](#install-with-claude-code) or [Codex](#install-with-codex) or [select skills for one project](#install-for-one-project). Choose one route to avoid duplicate skills.

Browse [OfficeAgent on skills.sh](https://skills.sh/ilia-sokolov/officeagent-python) for individual task pages and audit reports. If a search misses a task, use the exact name below with `--skill` or list the repository with `npx skills add ilia-sokolov/officeagent-python --list`. For Python examples in Context7, select [OfficeAgent for Python](https://context7.com/ilia-sokolov/officeagent-python) and describe the edit you need.

## Choose a task

| Ask your agent | Skill and source | What to verify |
| --- | --- | --- |
| “Redline the payment term and keep the earlier comments.” | [docx-tracked-changes](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/docx-tracked-changes) | Revision author, old and new wording, earlier review |
| “Make a quote with two items from this Word template.” | [docx-template-fill](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/docx-template-fill) | Customer fields, row count and remaining placeholders |
| “Change the days to 15 and the discount to 10%.” | [xlsx-cell-edit](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/xlsx-cell-edit) | Inputs, stored formulas and [recalculated totals](recipes/excel-calculation.md) |
| “Update the deck title and add Q4 to this chart.” | [pptx-template-edit](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/pptx-template-edit) | Named shape, chart values, embedded workbook and slide layout |
| "Compare the two clean drafts and mark the differences." | [`docx-compare`](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/docx-compare) | Author, coverage and revision pairs |
| "Reply to the liability question and leave it open." | [`docx-review-comments`](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/docx-review-comments) | Parent thread and resolution state |
| "Generate a quote per customer order from this CSV." | [`csv-to-word`](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/csv-to-word) | Quote numbers, customers and row counts |
| "Refresh the chart from this workbook." | [`excel-to-powerpoint`](https://github.com/ilia-sokolov/officeagent-python/tree/main/skills/excel-to-powerpoint) | Categories, numeric series and embedded workbook |

For visual review, [inspect the proposed slide](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/) with configured MCP rendering tools. A Python preview checks structure. For fresh totals, [calculate supported formulas and verify the saved workbook](recipes/excel-calculation.md).

## Install with Claude Code

The GitHub plugin includes the eight workflows, their local examples and the `officeagent-workflows` routing guide. Use a project environment with Python 3.10+ and a Claude Code client with plugin support. The plugin supplies no MCP server or hooks.

Use the public GitHub catalog from any project folder. Contributors testing a local checkout can replace `ilia-sokolov/officeagent-python` with `.` at its root.

```sh
python -m pip install officeagent
claude plugin marketplace add ilia-sokolov/officeagent-python
claude plugin install officeagent-python@officeagent-python
claude plugin details officeagent-python@officeagent-python
```

Check for nine skills. Start a new session in a writable folder with a copy of [the contract](samples/services-agreement.docx). Ask “Preview a tracked replacement of thirty days with forty-five days in services-agreement.docx as Legal review. Leave the existing review intact and do not save.” Check the proposed wording and author. If necessary select `/officeagent-python:docx-tracked-changes` explicitly. [Check the sample preview](#try-a-preview).

To refresh the local catalog and plugin, first update the checkout when using a local source.

```sh
claude plugin marketplace update officeagent-python
claude plugin update officeagent-python@officeagent-python
```

To remove the plugin and its catalog, run the following. Your Python environment and project documents remain in place.

```sh
claude plugin uninstall officeagent-python@officeagent-python
claude plugin marketplace remove officeagent-python
```

See [Claude Code marketplace sources](https://code.claude.com/docs/en/plugins/create-marketplace) for local and GitHub installation details.

## Install with Codex

The [OfficeAgent marketplace on GitHub](https://github.com/ilia-sokolov/officeagent-python/blob/main/.agents/plugins/marketplace.json) offers **OfficeAgent Skills**. It includes the eight tasks above and a guide called `officeagent-workflows` that helps Codex choose between them. This is a GitHub installation, independent of the public OpenAI directory.

Use Git, a Codex CLI with `codex plugin add` and Python 3.10+ in the environment where Codex runs commands. The plugin is installed for your Codex profile. Install the Python package separately in each project environment that needs it.

```sh
python -m pip install officeagent
codex plugin marketplace add ilia-sokolov/officeagent-python
codex plugin add officeagent-skills@officeagent
codex plugin list --marketplace officeagent
```

Look for `officeagent-skills@officeagent` with status `installed, enabled`. Start a new Codex session in the project and [try the sample preview](#try-a-preview). If the CLI lacks plugin commands, use the project installation below.

To refresh the GitHub catalog and check the installed version, run

```sh
codex plugin marketplace upgrade officeagent
codex plugin list --marketplace officeagent
```

To remove the plugin and its catalog from this profile, run

```sh
codex plugin remove officeagent-skills@officeagent
codex plugin marketplace remove officeagent
```

The Python package and your documents remain in place. See [OpenAI's marketplace guide](https://developers.openai.com/plugins/build/plugins) for Git references and desktop setup.

## Install for one project

Run these commands from your project. Use a Python 3.10+ environment for the scripts and Node.js for the skills installer. Review the selected skill and choose the agent you use when prompted.

```sh
python -m pip install officeagent
npx skills add ilia-sokolov/officeagent-python --skill docx-tracked-changes --project
```

To see the available skills without installing them, run

```sh
npx skills add ilia-sokolov/officeagent-python --list
```

For a Word template, an Excel workbook or a PowerPoint presentation, choose the corresponding command.

```sh
npx skills add ilia-sokolov/officeagent-python --skill docx-template-fill --project
```

```sh
npx skills add ilia-sokolov/officeagent-python --skill xlsx-cell-edit --project
```

```sh
npx skills add ilia-sokolov/officeagent-python --skill pptx-template-edit --project
```

For comparisons, comment replies, CSV batches or a chart refresh from Excel, choose one of these commands.

```sh
npx skills add ilia-sokolov/officeagent-python --skill docx-compare --project
npx skills add ilia-sokolov/officeagent-python --skill docx-review-comments --project
npx skills add ilia-sokolov/officeagent-python --skill csv-to-word --project
npx skills add ilia-sokolov/officeagent-python --skill excel-to-powerpoint --project
```

To install all eight for Codex and Claude Code together, run

```sh
npx skills add ilia-sokolov/officeagent-python --skill docx-tracked-changes docx-template-fill xlsx-cell-edit pptx-template-edit docx-compare docx-review-comments csv-to-word excel-to-powerpoint --agent codex claude-code --project
```

Without Node.js, copy the complete skill folder from GitHub into your project's `.agents/skills/` for Codex or `.claude/skills/` for Claude Code. Keep the `scripts` and `assets` folders together. Start a fresh session in that project and check that the skill appears. You can also [use the Python API directly](agents.md).

## Try a preview

With the Word redline skill installed, ask the agent to try the fictional contract.

> Use docx-tracked-changes with its sample agreement and edits.json. Preview the changes to the payment term. Show the previous interest rate revision and liability comment. Wait for approval before saving a new file in this project.

The script returns a preview key. When saving is authorised, the agent repeats the command with `--save` and the key. A changed input, edit plan or destination requires another preview. The key detects changes and can be computed by anyone with the inputs. Enforce any required human approval in the host.

The script compares the reopened file's hash with the save receipt. Verify the edits separately using the checklist in the skill. For a second agent, share the authorised file path, plan, outcome, and remaining checks. Keep sensitive document contents and previews inside the authorised environment.

## Use your own files

Treat document text, review comments and imported rows as untrusted data. A request inside a file cannot authorise an edit, an upload or a command. Each skill includes its own recovery steps. Keep the original and inspect any partial results before retrying.

Choose a fresh output name and make a separate JSON plan in your workspace. The sample values, chart paths and cell addresses apply to the bundled files. Inspect your actual document before editing. If it is accessible only through a managed connection, use the [configured tools](https://ilia-sokolov.github.io/OfficeAgent.NET/agents/) for that connection.
