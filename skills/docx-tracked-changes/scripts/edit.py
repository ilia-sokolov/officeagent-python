"""Preview a local DOCX edit. Save a new file only with the matching preview key."""
import argparse
import hashlib
import json
from pathlib import Path

import officeagent


def preview(doc, edits):
    old, new = edits["find"], edits["replace"]
    if not old.strip() or not new.strip() or old == new or not edits["author"].strip():
        raise ValueError("Provide the original text, different replacement and review author")
    note = edits.get("comment")
    for phrase in [old] + ([note["find"]] if note else []):
        hits = doc.find(phrase, case_sensitive=True)
        if len(hits) != 1:
            raise ValueError(f"Expected a single match for {phrase!r}, found {len(hits)}")
    doc.replace(old, new, case_sensitive=True)
    if note:
        doc.comment(note["find"], note["text"], author=edits["author"])
    return doc.preview()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--save", metavar="PREVIEW_KEY")
    args = parser.parse_args()
    if any(path.suffix.lower() != ".docx" for path in (args.source, args.output)):
        parser.error("Use .docx files")
    if args.output.exists() or args.output.is_symlink():
        parser.error("Choose a new output path")
    edits = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    with officeagent.open(args.source, track_changes=True, author=edits["author"]) as doc:
        report = preview(doc, edits)
        if not report["isValid"]:
            raise ValueError(report["errors"])
        # Bind the second invocation to the reviewed inputs and destination.
        inputs = [str(args.source.resolve()), doc.sha256, str(args.output.resolve()), edits]
        key = hashlib.sha256(json.dumps(inputs).encode()).hexdigest()
        if args.save is None:
            print(json.dumps({"previewKey": key, "output": str(args.output),
                              "changes": report["changes"]}))
            return
        if key != args.save:
            parser.error("Preview key mismatch. Review the current inputs again.")
        receipt = doc.save_as(args.output)
    with officeagent.open(args.output) as saved:
        if saved.sha256 != receipt["sha256"]:
            raise RuntimeError("Output exists but its hash differs from the save receipt")
        print(json.dumps({"output": str(args.output), "sha256": saved.sha256}))


if __name__ == "__main__":
    main()
