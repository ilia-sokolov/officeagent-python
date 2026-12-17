---
name: docx-compare
description: Compare two clean Word DOCX files and create a redline with tracked changes in Python. Use when a customer returns a revised contract without markup.
---

# Compare Word drafts

Use this skill with authorised local files and Python 3.10+ with the `officeagent` package. If setup is permitted, use `python -m pip install officeagent`. Keep managed documents on their authorised connection.

## Prepare and preview

Set the author for the new revisions. Use the original first and the revised file second. The helper adds only the operations from a complete comparison on those open snapshots. If there are no differences it reports that and writes nothing. If comparison is incomplete, inspect diagnostics for existing revisions, formatting, comments or structural differences. Never apply a partial plan.

Use [the plan](assets/edits.json) as a model for your own JSON. Resolve [the script](scripts/edit.py) and sample paths relative to this skill and choose a new output in a writable workspace.

```sh
python scripts/edit.py assets/agreement-ours.docx assets/agreement-theirs.docx redline.docx assets/edits.json
```

Read the preview. Stop for preview-only requests. When authorised, repeat the same command with `--save` and the returned `previewKey`. A changed input, plan or destination requires a fresh preview. The key detects changes and grants no permission.

## Verify the result

The helper reopens each output and checks its hash. Inspect insertions and deletions in Word with All Markup. The example changes Ltd to Group plc and twelve to twenty-four. Confirm the revision author and compare the final text with the revised draft.

[Example result](assets/expected.docx) · [Error recovery](https://ilia-sokolov.github.io/officeagent-python/agents/#recover-without-guessing)
