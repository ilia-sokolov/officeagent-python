"""Preview a local PPTX edit. Save a new file only with the matching preview key."""
import argparse
import hashlib
import json
from pathlib import Path

import officeagent


def preview(doc, edits):
    fields, chart = edits.get("fields", {}), edits.get("chart")
    if not fields and not chart:
        raise ValueError("Supply named fields, a chart update or both")
    tags = [slot["tag"] for slot in doc.slots]
    for tag, value in fields.items():
        if tags.count(tag) != 1:
            raise ValueError(f"Expected one named slide field for {tag!r}")
        doc.fill(tag, value)
    if chart:
        paths = [node["path"] for node in doc.nodes if node["kind"] == "chart"]
        if paths.count(chart["path"]) != 1:
            raise ValueError("Use the chart path from the current deck")
        categories, series = chart["categories"], chart["series"]
        if not categories or not series or any(len(v) != len(categories) for v in series.values()):
            raise ValueError("Provide one value per category for every series")
        doc.set_chart_data(chart["path"], categories, series)
    return doc.preview()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--save", metavar="PREVIEW_KEY")
    args = parser.parse_args()
    if any(path.suffix.lower() != ".pptx" for path in (args.source, args.output)):
        parser.error("Use .pptx files")
    if args.output.exists() or args.output.is_symlink():
        parser.error("Choose a new output path")
    edits = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    with officeagent.open(args.source) as doc:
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
