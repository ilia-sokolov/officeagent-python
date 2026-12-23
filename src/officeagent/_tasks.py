"""Offline workflow discovery and preview-first document shortcuts."""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import sys
from importlib.resources import files
from pathlib import Path

from . import __version__, default_client, open as open_document
from ._errors import (AlreadyExistsError, EngineError, OfficeAgentError, UnsupportedFileError,
                      WriteOutcomeUnknownError)

HELP = """
Python workflow commands (also accept --json):
  doctor                                 check client and engine versions
  capabilities                           formats, limits, operations and available tasks
  examples [--task NAME]                 offline sample inputs, code and expected checks
  redline FILE --plan PLAN.json [--author NAME]
  fill FILE --data FIELDS.json           object mapping field names to strings
  update-chart FILE --data DATA.csv [--chart PATH]
  calculate FILE                         recalculate supported Excel formulas
Preview by default. Supply -o NEW_FILE to save a new copy, or --dry-run to preview.
"""
COMMANDS = {"doctor", "capabilities", "examples", "redline", "update-chart", "calculate"}


class Parser(argparse.ArgumentParser):
    def error(self, message):
        raise ValueError(message)


def parse(args):
    command = args[0]
    parser = Parser(prog=f"officeagent {command}", allow_abbrev=False)
    parser.add_argument("--json", action="store_true")
    if command == "examples":
        parser.add_argument("--task")
    elif command not in ("capabilities", "doctor"):
        parser.add_argument("file", type=Path)
        dest = parser.add_mutually_exclusive_group()
        dest.add_argument("-o", "--output", type=Path)
        dest.add_argument("--dry-run", action="store_true")
        if command == "redline":
            parser.add_argument("--plan", type=Path, required=True)
            parser.add_argument("--author", default="OfficeAgent")
        elif command in ("fill", "update-chart"):
            parser.add_argument("--data", type=Path, required=True)
            if command == "update-chart":
                parser.add_argument("--chart")
    return parser.parse_args(args[1:])


def catalog():
    return json.loads(files("officeagent").joinpath("tasks.json").read_text(encoding="utf-8"))


def discover(command, options):
    if command == "examples":
        data = catalog()
        if options.task:
            data["tasks"] = [t for t in data["tasks"] if t["task"] == options.task]
            if not data["tasks"]:
                raise ValueError("Unknown task. Run officeagent examples for task names.")
        return data

    client = default_client()
    features = client.capabilities()
    info = {"officeagent": __version__, "engine": client.engine_version,
            "contract": client.contract_version, "calculation": bool(features.get("formulaCalculation"))}
    if command == "doctor":
        return {"ok": True, **info}
    return {**features, "versions": info, "tasks": [t["task"] for t in catalog()["tasks"]]}


def unique_fields(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ValueError(f"Duplicate JSON key: {key}")
        result[key] = value
    return result


def read_object(path):
    value = json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique_fields)
    if not isinstance(value, dict) or not value:
        raise ValueError("Expected a non-empty JSON object.")
    return value


def chart_data(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = csv.reader(stream, strict=True)
        header = [s.strip() for s in next(rows, [])]
        if len(header) < 2 or not all(header) or len(set(header)) != len(header):
            raise ValueError("CSV needs a category column and unique, named series.")
        categories = []
        series = {key: [] for key in header[1:]}
        for row in rows:
            if len(row) != len(header) or not row[0].strip():
                raise ValueError(f"Missing category or mismatched CSV width on line {rows.line_num}.")
            categories.append(row[0])
            for key, raw in zip(series, row[1:]):
                number = float(raw)
                if not math.isfinite(number):
                    raise ValueError("Chart data must be finite numbers.")
                series[key].append(number)
        if not categories:
            raise ValueError("The CSV has no data rows.")
        return categories, series


def prepare(doc, command, options):
    if command == "redline":
        plan = read_object(options.plan)
        ops = plan.get("operations")
        if (doc.format.lower() != "word" or set(plan) != {"operations"} or
                not isinstance(ops, list) or not ops):
            raise ValueError("Redline requires a Word document and a non-empty operations array.")
        for op in ops:
            if (not isinstance(op, dict) or op.get("op") != "changeText" or
                    set(op) - {"op", "target", "with", "granularity"} or
                    not isinstance(op.get("with"), str) or not isinstance(op.get("target"), dict)):
                raise ValueError("Use changeText with target and with. For other plans use preview/apply.")
            doc.add({**op, "mode": "Tracked"})
    elif command == "fill":
        for tag, value in read_object(options.data).items():
            if not tag.strip() or not isinstance(value, str):
                raise ValueError("Map non-empty field names to strings.")
            doc.fill(tag, value)
    else:
        matches = [node for node in doc.nodes if node["kind"] == "chart"
                   and (options.chart is None or node["path"] == options.chart)]
        if doc.format.lower() != "powerpoint" or len(matches) != 1:
            raise ValueError("Select exactly one PowerPoint chart with --chart and its inspected path.")
        doc.set_chart_data(matches[0]["path"], *chart_data(options.data))
    report = doc.preview()
    if not report["isValid"]:
        raise OfficeAgentError("Preview refused.", code="validation-failed", details=report)
    return report


def workflow(command, options):
    with open_document(options.file, track_changes=command == "redline",
                       author=getattr(options, "author", None)) as doc:
        if command == "calculate":
            calc = doc.calculate()
            report = dict(calc._asdict(), complete=calc.complete)
            if not calc.complete:
                raise OfficeAgentError("Calculation incomplete. Skipped caches may be stale. No file saved.",
                                       code="calculation-incomplete", details=report)
        else:
            report = prepare(doc, command, options)
        result = {"preview": options.output is None, "report": report}
        if options.output:
            if (options.output.resolve() == options.file.resolve() or options.output.exists()
                    or options.output.is_symlink()):
                raise AlreadyExistsError("Choose a new output file.")
            saved = doc.save_as(options.output)
            result["output"] = saved["path"]
            result["sha256"] = saved["sha256"]
            try:
                result["verified"] = hashlib.sha256(options.output.read_bytes()).hexdigest() == saved["sha256"]
            except OSError as exc:
                raise OfficeAgentError("Could not verify the saved copy.", code="verification-failed",
                                       details=result) from exc
            if not result["verified"]:
                raise OfficeAgentError("Saved file changed during verification.", code="verification-failed",
                                       details=result)
        return result


def run(args):
    try:
        options = parse(args)
        action = discover if args[0] in ("capabilities", "examples", "doctor") else workflow
        result = action(args[0], options)
        print(json.dumps(result, indent=None if options.json else 2, allow_nan=False))
        return 0
    except (OfficeAgentError, ValueError, OSError, csv.Error) as exc:
        if isinstance(exc, OfficeAgentError):
            code, details = exc.code, exc.details
            if isinstance(exc, WriteOutcomeUnknownError) or code == "verification-failed":
                status = 5
            elif isinstance(exc, EngineError) or code == "write-failed":
                status = 4
            elif isinstance(exc, UnsupportedFileError) or code == "not-found":
                status = 3
            else:
                status = 1
        elif isinstance(exc, OSError):
            code, details, status = "file-error", None, 3
        else:
            code, details, status = "usage", None, 2
        print(json.dumps({"code": code, "message": str(exc), "details": details, "exitCode": status}),
              file=sys.stderr)
        return status
