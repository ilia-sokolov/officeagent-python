"""Preview a Word comment reply and verify the reviewed inputs before saving a new copy."""
import argparse
import hashlib
import json
from pathlib import Path

import officeagent


def prepare(doc, edits):
    target = {"kind": "comment", "path": edits["path"]}
    matches = [node for node in doc.nodes
               if node["kind"] == "comment" and node["path"] == edits["path"]]
    if len(matches) != 1 or not edits["expect"] or matches[0]["anchor"]["expect"] != edits["expect"]:
        raise ValueError("Check the comment path and exact text in the current document")
    if not edits["author"].strip() or not edits["reply"].strip() or type(edits["resolve"]) is not bool:
        raise ValueError("Specify a reviewer, a reply and a boolean resolve decision")
    doc.add({"op": "comment", "target": target, "action": "Reply",
             "author": edits["author"], "text": edits["reply"]})
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    changes = list(report["changes"])
    if edits["resolve"]:
        # A second operation on the same thread needs its own batch in memory.
        doc.apply()
        doc.add({"op": "comment", "target": target, "action": "Resolve"})
        resolution = doc.preview()
        if not resolution["isValid"]:
            raise ValueError(resolution["errors"])
        changes.extend(resolution["changes"])
    return {"thread": matches[0]["summary"], "decision": edits, "changes": changes}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--save", metavar="PREVIEW_KEY")
    args = parser.parse_args()
    if args.source.suffix.lower() != ".docx" or args.output.suffix.lower() != ".docx":
        parser.error("Use .docx files")
    if args.output.exists() or args.output.is_symlink():
        parser.error("Choose a new output path")
    edits = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    with officeagent.open(args.source) as doc:
        inputs = [str(args.source.resolve()), doc.sha256, str(args.output.resolve()), edits]
        review = prepare(doc, edits)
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
