---
name: docx-tracked-changes
description: Redline an existing Word DOCX from local Python with OfficeAgent. Use for tracked replacements, reviewer attribution and optional comments while retaining earlier revisions. For filling tagged fields use a template workflow.
---

# Word tracked changes

Use this workflow for an authorised local copy. Keep managed IDs and session attachments on their configured connection. Use Python 3.10+ and the `officeagent` package. If installation is allowed, run `python -m pip install officeagent` in the working environment.

## Prepare the edit

Inspect `doc.nodes` for earlier revisions and comments before deciding which text to edit. Use `doc.find(phrase, case_sensitive=True)` to confirm one match in context. If there are multiple matches, narrow the phrase or use the [direct API](https://ilia-sokolov.github.io/officeagent-python/word-tracked-changes/) with an inspected occurrence. Never accept or reject unrelated revisions.

The helper makes one tracked replacement and optionally adds a comment to a separate, unchanged phrase. Supply the intended reviewer as `author`. Omit `comment` if no question was requested. Use `officeagent.open(source, track_changes=True, author=...)` for a larger plan.

## Preview and save

Run [edit.py](scripts/edit.py) with the source, a new output path and a JSON file modelled on [edits.json](assets/edits.json). Resolve script and asset paths relative to this skill. For a sample run from the skill folder, use a writable working directory for the output.

```sh
python scripts/edit.py assets/services-agreement.docx reviewed.docx assets/edits.json
```

Read the JSON preview and compare it with the requested changes. Stop here for a preview-only request. When authorised to save, repeat the command with `--save` followed by the returned `previewKey`. The key checks the input bytes, edits and paths. It does not grant permission. If the key changes, review the new preview. Never overwrite an earlier result.

## Check the copy

The script reopens the file and checks its hash against the receipt. Reopen the copy with `officeagent.open`. Compare the `revision` and `comment` nodes against the source, including author and text. Check the sample in Word with All Markup. The payment term changes to forty-five days and a new comment appears. The proposed 3% rate and the question about liability should still be there.

[Example input](assets/services-agreement.docx) · [Expected output](assets/expected.docx) · [Error recovery](https://ilia-sokolov.github.io/officeagent-python/agents/#recover-without-guessing)
