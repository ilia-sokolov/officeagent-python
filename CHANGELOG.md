# Changelog

## Unreleased

- Guides under `docs/` for tracked changes, Word templates, PowerPoint, Excel and a LangChain
  agent with human approval, each with a sample file; CI runs every example in them.
- The package description, keywords and links on PyPI now name tracked changes, comments and
  templates, and link the guides and this changelog.

## 0.1.0 — 2026-12-09

First release. Library contract 0.1.0; needs `officeagent-engine` 1.4.0 or later within 1.x.

- Open Word, PowerPoint and Excel files from a path or bytes; inspect, find, preview, apply,
  save, save as and get the bytes back.
- Edits by text (`replace`, `delete`, `comment`, `insert_paragraph_after`), named fields
  (`fill`), tables (`fill_table`, `append_rows`), cells (`set_cell`) and chart data
  (`set_chart_data`), or any plan operation through `add`. Word edits can be tracked changes
  under a named author.
- Template batches (`discover_template`, `preview_batch`, `populate`), all or nothing; report
  refresh from a workbook; Word compare and merge.
- Saves refuse a file changed since it was opened and an existing destination unless
  `overwrite=True`. An interrupted save raises `WriteOutcomeUnknownError`, which
  `reconcile()` settles by hashing the file.
- An `officeagent` command (also `python -m officeagent`) that runs the engine's command line:
  replace, comment, fill, apply, preview, refresh, compare, templates and more, with exit codes.
- Typed exceptions carrying the engine's wire codes. An engine that does not answer the
  handshake, or speaks another contract, is refused with `EngineVersionMismatch`.
