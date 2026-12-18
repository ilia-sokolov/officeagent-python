---
name: pptx-template-edit
description: Edit a PPTX template in Python with OfficeAgent. Fill named slide placeholders, change presentation titles or update native PowerPoint chart data while keeping the deck layout. Use excel-to-powerpoint for workbook inputs.
---

# PowerPoint template edits

Use this workflow for an authorised local copy. Keep managed IDs and session attachments on their configured connection. Use Python 3.10+ and the `officeagent` package. If installation is allowed, run `python -m pip install officeagent` in the working environment.

## Prepare the edit

Inspect `deck.slots` for exact field tags. Use `deck.nodes` to identify the chart by slide, name and current path. A repeated title may need a qualified tag like `slide256/Title 1`. Paths and IDs in the example belong to that deck only.

Supply `fields`, one `chart`, or both. Chart updates replace the dataset. Include retained quarters and series along with new values in category order. Scatter, bubble, surface and stock charts are unsupported. For additional operations see the [deck walkthrough](https://ilia-sokolov.github.io/officeagent-python/powerpoint/).

## Preview and save

Run [edit.py](scripts/edit.py) with the source, a new output path and a JSON file modelled on [edits.json](assets/edits.json). Resolve script and asset paths relative to this skill. For a sample run from the skill folder, use a writable working directory for the output.

```sh
python scripts/edit.py assets/quarterly-review.pptx updated.pptx assets/edits.json
```

Read the JSON preview and compare it with the requested changes. Stop here for a preview-only request. When authorised to save, repeat the command with `--save` followed by the returned `previewKey`. The key checks the input bytes, edits and paths. It does not grant permission. If the key changes, review the new preview. Never overwrite an earlier result.

## Check the copy

The script reopens the file and checks its hash against the receipt. Reopen the copy and check slide count and text. Inspect the chart and its embedded workbook via Edit Data in PowerPoint. For the example expect three slides, a Q4 Client Review title, and a fourth category with Revenue 52.5 and Target 52. Check that the labels fit.

[Example input](assets/quarterly-review.pptx) · [Expected output](assets/expected.pptx) · [Error recovery](https://ilia-sokolov.github.io/officeagent-python/agents/#recover-without-guessing)
