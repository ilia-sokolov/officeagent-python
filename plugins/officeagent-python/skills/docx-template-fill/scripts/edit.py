"""Preview a local DOCX edit. Save a new file only with the matching preview key."""
import argparse
import hashlib
import json
from pathlib import Path

import officeagent


def prepare(doc, edits, name):
    template = officeagent.discover_template(doc)
    values = edits["values"]
    required = {slot["name"] for slot in template["slots"] if slot["bindable"]}
    if set(values) != required:
        raise ValueError(f"Expected exactly these fields: {sorted(required)}")
    binding = {"values": values}
    rows = template["repeatingRows"]
    if rows or "records" in edits:
        if len(rows) != 1 or not edits.get("records"):
            raise ValueError("Expected one repeating row and at least one record")
        row = rows[0]
        if any(set(record) != set(row["fields"]) for record in edits["records"]):
            raise ValueError(f"Expected line item fields: {row['fields']}")
        binding["repeatingTables"] = [{"tablePath": row["tablePath"],
                                       "templateRowIndex": row["templateRowIndex"],
                                       "records": edits["records"]}]
    return [{"outputName": name, "binding": binding}]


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
    with officeagent.open(args.source) as doc:
        items = prepare(doc, edits, args.output.name)
        report = officeagent.preview_batch(doc, items)
        if not report["isValid"]:
            raise ValueError(report["items"], report["diagnostics"])
        # Bind the second invocation to the reviewed inputs and destination.
        inputs = [str(args.source.resolve()), doc.sha256, str(args.output.resolve()), edits]
        key = hashlib.sha256(json.dumps(inputs).encode()).hexdigest()
        if args.save is None:
            print(json.dumps({"previewKey": key, "output": str(args.output),
                              "items": report["items"], "binding": items[0]["binding"]}))
            return
        if key != args.save:
            parser.error("Preview key mismatch. Review the current inputs again.")
        receipt, = officeagent.populate(doc, items, args.output.parent, token=report["token"])
    with officeagent.open(args.output) as saved:
        if saved.sha256 != receipt["sha256"]:
            raise RuntimeError("Output exists but its hash differs from the save receipt")
        print(json.dumps({"output": str(args.output), "sha256": saved.sha256}))


if __name__ == "__main__":
    main()
