"""Preview a chart refresh from a workbook and verify the reviewed inputs before saving a new copy."""
import argparse
import hashlib
import json
import math
from pathlib import Path

import officeagent


def prepare(doc, book, edits):
    sheet, = [s for s in book.sheets if s["name"] == edits["sheet"]]
    cells = {c["anchor"]["address"]: c for c in book.cells
             if c["anchor"]["sheetId"] == sheet["sheetId"]}

    def read(address, numeric=False):
        cell = cells.get(address)
        if not cell or cell["formula"] is not None or not cell["displayValue"]:
            raise ValueError(f"{address} needs a nonempty literal. Supply verified values, not formulas.")
        if not numeric:
            return cell["displayValue"]
        # Never turn a shared-string index or cached formula result into a data point.
        if cell["rawValue"] != cell["displayValue"]:
            raise ValueError(f"Use a plain numeric value at {address}")
        value = float(cell["displayValue"])
        if not math.isfinite(value):
            raise ValueError(f"Invalid value at {address}")
        return value

    categories = [read(a) for a in edits["categories"]]
    series = {key: [read(a, True) for a in addresses] for key, addresses in edits["series"].items()}
    if not categories or not series or any(len(row) != len(categories) for row in series.values()):
        raise ValueError("Supply one numeric cell per category for each series")
    charts = [node["path"] for node in doc.nodes if node["kind"] == "chart"]
    if charts.count(edits["chart"]) != 1:
        raise ValueError("Choose one chart path from the deck")
    doc.set_chart_data(edits["chart"], categories, series)
    report = doc.preview()
    if not report["isValid"]:
        raise ValueError(report["errors"])
    return {"categories": categories, "series": series, "changes": report["changes"]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("workbook", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--save", metavar="PREVIEW_KEY")
    args = parser.parse_args()
    if args.source.suffix.lower() != ".pptx" or args.output.suffix.lower() != ".pptx":
        parser.error("Use .pptx files")
    if args.output.exists() or args.output.is_symlink():
        parser.error("Choose a new output path")
    edits = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    with officeagent.open(args.source) as doc:
        inputs = [str(args.source.resolve()), doc.sha256, str(args.output.resolve()), edits]
        inputs.append(str(args.workbook.resolve()))
        with officeagent.open(args.workbook) as other:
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
