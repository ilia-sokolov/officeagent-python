---
name: docx-template-fill
description: Fill an existing Word DOCX template with OfficeAgent in Python. Use for tagged content controls, bookmarks, customer quotes and repeating line items. For tracked edits to prose use a redline workflow.
---

# Word template fill

Use this workflow for an authorised local copy. Keep managed IDs and session attachments on their configured connection. Use Python 3.10+ and the `officeagent` package. If installation is allowed, run `python -m pip install officeagent` in the working environment.

## Prepare the edit

Call `officeagent.discover_template(source)` first. Map the exact bindable slot names to `values`. For a table, check `repeatingRows` and supply one entry in `records` per requested row, using all the discovered field names. Keep display strings such as prices and dates in the intended format. Do not invent missing fields.

The helper handles a single DOCX with scalar fields and at most one repeating row. Omit `records` for a scalar-only template. For multiple outputs follow the [CSV batch recipe](https://ilia-sokolov.github.io/officeagent-python/recipes/csv-to-word/). Pass the valid `preview_batch` token and unchanged items to `populate`.

## Preview and save

Run [edit.py](scripts/edit.py) with the source, a new output path and a JSON file modelled on [edits.json](assets/edits.json). Resolve script and asset paths relative to this skill. For a sample run from the skill folder, use a writable working directory for the output.

```sh
python scripts/edit.py assets/quote-template.docx Q-2026-0143.docx assets/edits.json
```

Read the JSON preview and compare it with the requested changes. Stop here for a preview-only request. When authorised to save, repeat the command with `--save` followed by the returned `previewKey`. The key checks the input bytes, edits and paths. It does not grant permission. If the key changes, review the new preview. Never overwrite an earlier result.

## Check the copy

The script reopens the file and checks its hash against the receipt. Reopen the copy and check `doc.text` for the intended customer, item descriptions and unresolved placeholders. Count rows in the intended table and check layout in Word when it matters. The example creates quote Q-2026-0143 for Contoso Ltd with two items and the original terms.

[Example input](assets/quote-template.docx) · [Expected output](assets/expected.docx) · [Error recovery](https://ilia-sokolov.github.io/officeagent-python/agents/#recover-without-guessing)
