"""Preview a tracked comparison and verify the reviewed inputs before saving a new copy."""
import argparse
import hashlib
import json
from pathlib import Path

import officeagent


def prepare(doc, revised, edits):
    if not edits["author"].strip():
        raise ValueError("Supply the reviewer name")
    result = officeagent.compare(doc, revised)
    if not result["isComplete"] or result["plan"] is None:
        raise ValueError("No complete comparison plan", result["diagnostics"])
    if doc.sha256 != result["originalSha256"]:
        raise ValueError("Compare the current original again")
    for operation in result["plan"]["operations"]:
        if operation["op"] == "changeText":
            operation = {**operation, "granularity": "Minimal"}
        doc.add(operation)
    if not doc.pending:
        print(json.dumps({"changes": [], "message": "No changes to mark"}))
        raise SystemExit(0)
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    return {"changes": report["changes"], "author": edits["author"]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("revised", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--save", metavar="PREVIEW_KEY")
    args = parser.parse_args()
    if args.source.suffix.lower() != ".docx" or args.output.suffix.lower() != ".docx":
        parser.error("Use .docx files")
    if args.output.exists() or args.output.is_symlink():
        parser.error("Choose a new output path")
    edits = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    with officeagent.open(args.source, track_changes=True, author=edits["author"]) as doc:
        inputs = [str(args.source.resolve()), doc.sha256, str(args.output.resolve()), edits]
        inputs.append(str(args.revised.resolve()))
        with officeagent.open(args.revised) as other:
            inputs.append(other.sha256)
            review = prepare(doc, other, edits)
        key = hashlib.sha256(json.dumps(inputs).encode()).hexdigest()
        if args.save is None:
            print(json.dumps({"previewKey": key, "output": str(args.output), **review}))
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
