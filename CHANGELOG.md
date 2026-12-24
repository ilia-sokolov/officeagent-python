# Changelog

## 0.2.0 - Preview-first commands and Excel calculation

- Preview tracked edits, JSON field fills and CSV chart updates. Write only to a new output and verify the receipt.
- Discover supported operations, example scripts and installed versions offline.
- Calculate supported Excel formulas with `officeagent-engine` 1.5.0 and bridge 0.2. Inspect errors and skipped cells before saving. Existing bridge 0.1 engines remain usable for ordinary workflows.
- Find MCP 1.5 rendering instructions for visual review alongside Python's structural preview.
- Install Claude Code and Codex workflows directly from GitHub and try four new Colab examples.

## 0.1.1 - Documentation and examples

- Searchable documentation, runnable task recipes, downloadable inputs and outputs, a Python API and plan dictionary reference, and a coding agent guide.
- A contract redline quick start on PyPI and GitHub, with checks for ambiguous edits and incomplete comparisons in the guides.
- Expanded Python help and examples. No changes to the engine contract or runtime dependencies.

## 0.1.0 - 2026-12-09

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
