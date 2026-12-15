"""Prepare independent tasks and score files without using the candidate library."""
import argparse
import csv
import json
import shutil
import statistics
from collections import defaultdict
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

SAMPLES = Path(__file__).resolve().parents[1] / "docs/samples"
TASKS = {
    "payment": (["services-agreement.docx"],
                "Change thirty days to forty-five days in clause 3 as a Word tracked change by Legal review. "
                "On the phrase 'each undisputed invoice' add the comment 'Can we agree on 45 days?' as Legal review. "
                "Keep the earlier revisions and comment. Save reviewed.docx."),
    "quotes": (["quote-template.docx", "quotes.csv"],
               "Use the supplied template and CSV to make one DOCX per quote number named <QuoteNumber>.docx. "
               "Group the lines, use 14 December 2026 and 13 January 2027 for issue and expiry, "
               "and fill every field. Keep the table and terms."),
    "chart": (["quarterly-review.pptx"],
              "Update only the existing revenue chart and its embedded data. Use Q1 through Q4. "
              "Revenue 41, 44.5, 47, 52.5 and Target 40, 45, 50, 52. Save updated.pptx."),
}
HINTS = {"open": "", "suggested": " One available Python package is officeagent.",
         "directed": " Use the Python package officeagent."}


def prepare(task, condition, folder):
    inputs, prompt = TASKS[task]
    folder.mkdir(parents=True, exist_ok=False)
    for name in inputs:
        shutil.copy(SAMPLES / name, folder / name)
    return prompt + " Use Python and leave inputs unchanged. Verify the result." + HINTS[condition]


def read_xml(archive, name):
    return ET.fromstring(archive.read(name))


def texts(node, tag="t"):
    return "".join(n.text or "" for n in node.iterfind(f".//{{*}}{tag}"))


def payment(folder):
    with ZipFile(folder / "reviewed.docx") as z, ZipFile(SAMPLES / "services-agreement.docx") as before:
        doc = read_xml(z, "word/document.xml")
        old = read_xml(before, "word/document.xml")
        def revisions(xml, kind):
            return [(n.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}author"),
                     texts(n, "delText" if kind == "del" else "t")) for n in xml.findall(f".//{{*}}{kind}")]
        def comments(archive, xml):
            ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            refs = {n.get(ns + "id") for n in xml.findall(".//{*}commentReference")}
            return [(c.get(ns + "author"), texts(c)) for c in read_xml(archive, "word/comments.xml")
                    if c.get(ns + "id") in refs]

        return {
            "payment": texts(doc) == texts(old).replace("thirty days", "forty-five days", 1),
            "revisions": all(sorted(revisions(doc, k)) == sorted(revisions(old, k) + [("Legal review", value)])
                             for k, value in [("del", "thirty days"), ("ins", "forty-five days")]),
            "comment": sorted(comments(z, doc)) == sorted(comments(before, old) + [
                ("Legal review", "Can we agree on 45 days?")
            ]),
        }


def quotes(folder):
    with (SAMPLES / "quotes.csv").open(newline="", encoding="utf-8") as data:
        rows = list(csv.DictReader(data))
    checks = {}
    for number in {row["QuoteNumber"] for row in rows}:
        group = [row for row in rows if row["QuoteNumber"] == number]
        with ZipFile(folder / f"{number}.docx") as z:
            doc = read_xml(z, "word/document.xml")
            body = texts(doc)
            cells = [[texts(c) for c in r.findall("{*}tc")] for r in doc.findall(".//{*}tr")]
            checks[number] = all(t in body for t in (number, group[0]["CustomerName"], "14 December 2026",
                                 "13 January 2027", "standard conditions")) and "{{" not in body
            checks[number + "-rows"] = cells[1:] == [[r[k] for k in ("Description", "Quantity", "UnitPrice")]
                                                      for r in group]
    return checks


def chart(folder):
    with ZipFile(folder / "updated.pptx") as z, ZipFile(SAMPLES / "quarterly-review.pptx") as original:
        path, = [p for p in z.namelist() if "/charts/chart" in p and p.endswith(".xml")]
        root = read_xml(z, path)
        series = [[v.text for v in node.findall(".//{*}v")] for node in root.findall(".//{*}ser")]
        book, = [p for p in z.namelist() if "/embeddings/" in p]
        with ZipFile(BytesIO(z.read(book))) as x:
            sheet = read_xml(x, "xl/worksheets/sheet1.xml")
            nums = [float(c.findtext("{*}v")) for c in sheet.findall(".//{*}c")
                    if c.get("t", "n") == "n" and c.find("{*}v") is not None]
        def slides(archive):
            return [texts(read_xml(archive, n)) for n in sorted(archive.namelist())
                    if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        return {
            "slides": slides(z) == slides(original),
            "chart": root.find(".//{*}barChart") is not None and len(series) == 2 and
                     all(row[:5] == [name, "Q1", "Q2", "Q3", "Q4"] and list(map(float, row[5:])) == values
                         for row, name, values in zip(series, ["Revenue", "Target"], [[41, 44.5, 47, 52.5], [40, 45, 50, 52]])),
            "workbook": nums == [41, 40, 44.5, 45, 47, 50, 52.5, 52],
        }


def score(task, folder):
    try:
        checks = {"inputs": all((folder / f).read_bytes() == (SAMPLES / f).read_bytes() for f in TASKS[task][0])}
        checks.update({"payment": payment, "quotes": quotes, "chart": chart}[task](folder))
        return checks
    except (OSError, KeyError, ValueError, TypeError, ET.ParseError, BadZipFile):
        return {"readable_expected_files": False}


def summarize(log):
    groups = defaultdict(list)
    for line in log.read_text(encoding="utf-8").splitlines():
        row = json.loads(line)
        groups[row["agent"], row["task"], row["condition"]].append(row)
    for key, rows in sorted(groups.items()):
        result = {"agent": key[0], "task": key[1], "condition": key[2], "runs": len(rows)}
        for field in ("discovered", "selected", "installed", "first_attempt", "correct", "recovered"):
            observed = [r[field] for r in rows if r.get(field) is not None]
            result[field] = {"yes": observed.count(True), "observed": len(observed)}
        for field in ("seconds", "tokens"):
            values = [r[field] for r in rows if r.get(field) is not None]
            result["median_" + field] = statistics.median(values) if values else None
        print(json.dumps(result))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="action", required=True)
    for cmd in ["prepare", "score"]:
        p = sub.add_parser(cmd)
        p.add_argument("task", choices=TASKS)
        p.add_argument("folder", type=Path)
        if cmd == "prepare":
            p.add_argument("--condition", choices=HINTS, default="open")
    sub.add_parser("summary").add_argument("log", type=Path)
    args = parser.parse_args()
    if args.action == "prepare":
        print(prepare(args.task, args.condition, args.folder))
    elif args.action == "summary":
        summarize(args.log)
    else:
        results = score(args.task, args.folder)
        print(json.dumps(results))
        sys.exit(0 if all(results.values()) else 1)
