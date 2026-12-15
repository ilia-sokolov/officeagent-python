# Which Python library should I use for Office files?

Start with the artifact the recipient needs. A blank proposal, a Jinja template and a contract
under review can all end in .docx. They call for different features.

| Task | Candidate and documented feature | How to evaluate OfficeAgent |
| --- | --- | --- |
| Compose a new Word report | [python-docx](https://python-docx.readthedocs.io/en/latest/) builds paragraphs, pictures and tables from Python. | OfficeAgent starts with an existing file. Use a prepared template for recurring reports. |
| Generate documents with template logic | [docxtpl](https://docxtpl.readthedocs.io/en/latest/) supports Jinja tags and filters inside Word. | [Try Word controls, bookmarks and repeating rows](word-templates.md) when template owners maintain the fields in Word. |
| Produce tracked Word revisions | [Stemma](https://stemma.sh/guides/python-docx-tracked-changes) demonstrates native Word edits and revision decisions. | [Run the same payment edit](recipes/tracked-changes.md). Check prior comments and revisions as well as the new edit. |
| Replace PowerPoint chart data | [python-pptx](https://python-pptx.readthedocs.io/en/latest/api/chart.html#pptx.chart.chart.Chart.replace_data) exposes `Chart.replace_data`. | [Update the existing chart](recipes/powerpoint-chart.md) when a preview and named slide fields are useful too. |
| Build a workbook or work cell by cell | [openpyxl](https://openpyxl.readthedocs.io/en/stable/tutorial.html) creates and loads workbooks and documents limitations on preserving shapes. | [Change selected inputs](excel.md) when the same application also updates presentations or documents. Recalculate before relying on totals. |

## Run a small comparison

These are documented capabilities, not a head-to-head performance test. Use identical input copies
and record the package version, runtime and any manual repairs for each candidate.

1. In the [contract](samples/services-agreement.docx), replace thirty days with forty-five under a new author.
   Reject only the new edit in Word. Verify the original payment term, interest-rate revision and liability comment.
2. Fill the [quote](samples/quote-template.docx) using the [CSV](samples/quotes.csv).
   Check for two files and three total detail rows. Remove a required value and check what was written.
3. In the [deck](samples/quarterly-review.pptx), append 52.5 revenue and 52 target for Q4.
   Open Edit Data and check both series, the axis and the original slide layout.
4. In the [workbook](samples/pricing-model.xlsx), change B2 to 15 and the discount to 10%.
   Compare the formula, cached results and the recalculated total of 21,438.

For larger workloads, repeat the exercise on representative documents you are authorised to use.
A successful preview covers the proposed operations. Office rendering, formula evaluation and
reviewer approval remain separate checks.
