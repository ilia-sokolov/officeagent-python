"""Preview a batch of quotes and verify the reviewed inputs before saving a new folder."""
import argparse
import csv
import hashlib
import io
import json
import re
from pathlib import Path

import officeagent


def prepare(doc, data, edits):
    row, = officeagent.discover_template(doc)["repeatingRows"]
    columns = {"QuoteNumber", "CustomerName", *row["fields"]}
    reader = csv.DictReader(io.StringIO(data.decode("utf-8-sig"), newline=""))
    if not reader.fieldnames or set(reader.fieldnames) != columns or len(reader.fieldnames) != len(columns):
        raise ValueError(f"Expected CSV columns {sorted(columns)}")
    if set(edits) != {"QuoteDate", "ValidUntil"} or not all(v.strip() for v in edits.values()):
        raise ValueError("Supply both dates")
    groups = {}
    for line in reader:
        if None in line or any(not v or not v.strip() for v in line.values()):
            raise ValueError(f"Check CSV row {reader.line_num}")
        number, name = line.pop("QuoteNumber"), line.pop("CustomerName")
        if not re.fullmatch(r"Q-[0-9]{4}-[0-9]{4}", number):
            raise ValueError(f"Invalid quote number on row {reader.line_num}")
        owner, lines = groups.setdefault(number, (name, []))
        if owner != name:
            raise ValueError(f"Conflicting customers for {number}")
        lines.append(line)
    if not groups:
        raise ValueError("No quotes")
    return [{
        "outputName": f"{number}.docx",
        "binding": {
            "values": {"QuoteNumber": number, "CustomerName": name, **edits},
            "repeatingTables": [{"tablePath": row["tablePath"],
                                 "templateRowIndex": row["templateRowIndex"], "records": lines}],
        },
    } for number, (name, lines) in groups.items()]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("csv", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("plan", type=Path)
    parser.add_argument("--save", metavar="PREVIEW_KEY")
    args = parser.parse_args()
    if args.source.suffix.lower() != ".docx":
        parser.error("Use .docx files")
    if args.output.exists() or args.output.is_symlink():
        parser.error("Choose a new output path")
    edits = json.loads(args.plan.read_text(encoding="utf-8-sig"))
    with officeagent.open(args.source) as doc:
        inputs = [str(args.source.resolve()), doc.sha256, str(args.output.resolve()), edits]
        inputs.append(str(args.csv.resolve()))
        data = args.csv.read_bytes()
        inputs.append(hashlib.sha256(data).hexdigest())
        items = prepare(doc, data, edits)
        report = officeagent.preview_batch(doc, items)
        if not report["isValid"]:
            raise ValueError(report["items"], report["diagnostics"])
        review = {"items": report["items"], "bindings": items}
        key = hashlib.sha256(json.dumps(inputs).encode()).hexdigest()
        if args.save is None:
            print(json.dumps({"previewKey": key, "output": str(args.output), **review}))
            return
        if key != args.save:
            parser.error("Preview key mismatch. Review the current inputs again.")
        args.output.mkdir()
        receipts = officeagent.populate(doc, items, args.output, token=report["token"])
    if len(receipts) != len(items):
        raise RuntimeError("Unexpected output count. Inspect the new folder.")
    results = {}
    for item, receipt in zip(items, receipts):
        path = args.output / item["outputName"]
        with officeagent.open(path) as saved:
            if saved.sha256 != receipt["sha256"]:
                raise RuntimeError(f"Check the saved copy at {path}")
            results[path.name] = saved.sha256
    print(json.dumps({"output": str(args.output), "files": results}))


if __name__ == "__main__":
    main()
