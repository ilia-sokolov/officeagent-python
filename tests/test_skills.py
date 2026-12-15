"""Run each skill as an independent installation and inspect the saved packages."""
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import officeagent
import pytest


ROOT = Path(__file__).resolve().parents[1]
SKILLS = ROOT / "skills"
CASES = {
    "docx-tracked-changes": "services-agreement.docx",
    "docx-template-fill": "quote-template.docx",
    "xlsx-cell-edit": "pricing-model.xlsx",
    "pptx-template-edit": "quarterly-review.pptx",
}
if not os.environ.get(officeagent.ENGINE_VARIABLE):
    pytest.importorskip("officeagent_engine")


def _cells(package):
    sheet = ET.fromstring(package.read("xl/worksheets/sheet1.xml"))
    return {c.get("r"): "".join(c.itertext()) for c in sheet.findall(".//{*}c")}


def _verify(skill, output):
    with ZipFile(output) as package:
        if skill == "docx-tracked-changes":
            doc = ET.fromstring(package.read("word/document.xml"))
            comments = ET.fromstring(package.read("word/comments.xml"))
            for tag, texts in [("ins", ["forty-five days", "3% above base rate"]),
                               ("del", ["thirty days", "2% above base rate"])]:
                changes = doc.findall(f".//{{*}}{tag}")
                assert ["".join(c.itertext()) for c in changes] == texts
                assert "Legal review" in changes[0].attrib.values()
            assert len(comments) == 2
            assert "twelve-month cap" in "".join(comments[0].itertext())
            assert "Can we agree on 45 days?" in "".join(comments[1].itertext())
        elif skill == "docx-template-fill":
            doc = ET.fromstring(package.read("word/document.xml"))
            text = "".join(doc.itertext())
            assert "Contoso Ltd" in text and "Q-2026-0143" in text and "{{" not in text
            header, first, second = doc.findall(".//{*}tr")
            assert "Description" in "".join(header.itertext())
            assert "Discovery workshop" in "".join(first.itertext())
            assert "Implementation (days)" in "".join(second.itertext())
            assert "Our standard conditions of sale apply" in text
        elif skill == "xlsx-cell-edit":
            cells = _cells(package)
            assert cells["B2"] == "15" and cells["C6"] == "Discount 10%"
            assert cells["D6"] == "-ROUND(D5*0.1,2)"
            assert cells["D8"].startswith("D5+D6+D7")
        elif skill == "pptx-template-edit":
            assert b"Q4 Client Review" in package.read("ppt/slides/slide1.xml")
            chart = ET.fromstring(package.read("ppt/slides/charts/chart1.xml"))
            series = chart.findall(".//{*}ser")
            values = [[v.text for v in s.findall(".//{*}val//{*}pt/{*}v")] for s in series]
            assert values == [["41", "44.5", "47", "52.5"], ["40", "45", "50", "52"]]
            embedded, = [name for name in package.namelist() if "/embeddings/" in name]
            with ZipFile(BytesIO(package.read(embedded))) as book:
                cells = _cells(book)
                assert [cells[x] for x in ("A5", "B5", "C5")] == ["Q4", "52.5", "52"]


@pytest.mark.parametrize("skill,source", CASES.items())
def test_preview_and_new_copy(tmp_path, skill, source):
    install = shutil.copytree(SKILLS / skill, tmp_path / "installed")
    assets = install / "assets"
    original = assets / source
    before = (ROOT / "docs/samples" / source).read_bytes()
    assert original.read_bytes() == before
    output = tmp_path / ("new copy" + original.suffix)
    plan = assets / "edits.json"

    def run(*args, success=True):
        result = subprocess.run(
            [sys.executable, install / "scripts/edit.py", original, output, plan, *args],
            cwd=tmp_path, capture_output=True, text=True, timeout=60,
        )
        if success:
            assert result.returncode == 0, result.stderr
            return json.loads(result.stdout)
        assert result.returncode != 0
        return result.stderr

    preview = run()
    assert preview.get("changes") or preview.get("items")
    assert not output.exists()
    key = preview["previewKey"]
    # Repack the same content with different bytes to simulate an intervening save.
    with ZipFile(original, "a") as archive:
        archive.comment = b"changed"
    assert "Preview key mismatch" in run("--save", key, success=False)
    assert not output.exists()
    original.write_bytes(before)
    receipt = run("--save", key)
    assert original.read_bytes() == before
    saved = output.read_bytes()
    assert receipt["sha256"] == sha256(saved).hexdigest()
    for path in (output, assets / ("expected" + original.suffix)):
        _verify(skill, path)
    assert "new output path" in run("--save", key, success=False)
    assert output.read_bytes() == saved


@pytest.mark.parametrize("skill", CASES)
def test_invalid_plan_does_not_save(tmp_path, skill):
    folder = SKILLS / skill
    source = folder / "assets" / CASES[skill]
    edits = json.loads((folder / "assets/edits.json").read_text(encoding="utf-8"))
    if skill == "docx-tracked-changes":
        edits["find"] = "the"
    elif skill == "docx-template-fill":
        del edits["records"][0]["Quantity"]
    elif skill == "xlsx-cell-edit":
        edits["cells"]["B2"]["formula"] = "1+1"
    else:
        edits["chart"]["series"]["Revenue"].pop()
    plan = tmp_path / "invalid.json"
    plan.write_text(json.dumps(edits), encoding="utf-8")
    output = tmp_path / ("result" + source.suffix)
    result = subprocess.run([sys.executable, folder / "scripts/edit.py", source, output, plan],
                            cwd=tmp_path, capture_output=True, timeout=60)
    assert result.returncode != 0 and b"ValueError" in result.stderr
    assert not output.exists()
