# Python recipes for Office files

Start with the change you need to make. Each guide includes a runnable example and a way to check the output. The [JSON task index](tasks.json) lists selected workflows with Markdown sources, dependencies, downloadable files and verification steps.

[Render a chart before saving](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/) · [Verify a managed edit](https://ilia-sokolov.github.io/OfficeAgent.NET/managed-edit/)

## Word documents under review

- [Create tracked changes without Microsoft Word](tracked-changes.md)
- [Compare clean drafts and generate a redline](compare-docx.md)
- [Preserve earlier revisions and comments with python-docx and OfficeAgent](preserve-review.md)
- [Reply to a specific comment thread](comments.md)
- [Read, accept or reject revisions](revisions.md)
- [Replace text while keeping surrounding formatting](replace-text.md)
- [Require human approval for an agent’s proposal](agent-approval.md)

## Templates and data

- [Fill content controls and bookmarks](content-controls.md)
- [Render a contract with docxtpl, then redline it](docxtpl-review.md)
- [Populate a Word quote from a pandas DataFrame](pandas-word.md)
- [Generate one Word document per quote number from CSV](csv-to-word.md)

## Excel workbooks

- [Change cells and formulas without rebuilding a workbook](excel-formulas.md)
- [Distinguish a formula from its cached result with openpyxl](excel-cache.md)
- [Calculate and save the new total with OfficeAgent](excel-calculation.md)

## PowerPoint presentations

- [Fill named fields and verify them with python-pptx](powerpoint-template.md)
- [Update a native chart and its embedded spreadsheet](powerpoint-chart.md)
- [Refresh a PowerPoint chart from an Excel workbook](excel-to-powerpoint.md)
- [Populate a chart from a pandas DataFrame](../integrations.md#build-a-powerpoint-chart-from-a-pandas-dataframe)
