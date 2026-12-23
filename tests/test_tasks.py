"""Real commands against immutable samples and both bridge generations."""
import json
import os
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import pytest

import officeagent
from officeagent import _cli

SAMPLES = Path(__file__).resolve().parents[1] / "docs" / "samples"


@pytest.fixture
def engine():
    if not os.getenv("OFFICEAGENT_ENGINE"):
        pytest.importorskip("officeagent_engine")
    return officeagent.default_client()


def invoke(capsys, *args, status=0):
    code = _cli.main([*map(str, args), "--json"])
    out, err = capsys.readouterr()
    assert code == status, (out, err)
    return json.loads(err if status else out)


def test_examples_work_without_engine(tmp_path, monkeypatch, capsys):
    monkeypatch.setenv("OFFICEAGENT_ENGINE", str(tmp_path / "missing"))
    task, = invoke(capsys, "examples", "--task", "tracked-changes")["tasks"]
    assert "doc.replace" in task["python"][0] and task["verify"]
    assert invoke(capsys, "examples", "--task", "missing", status=2)["code"] == "usage"


def test_discovery(engine, capsys):
    info = invoke(capsys, "doctor")
    report = invoke(capsys, "capabilities")
    assert report["versions"]["contract"] == info["contract"] == engine.contract_version
    assert "tracked-changes" in report["tasks"]
    assert bool(report["formulaCalculation"]) == info["calculation"]


def test_redline(engine, capsys, tmp_path):
    original = SAMPLES / "services-agreement.docx"
    before = original.read_bytes()
    plan, output = tmp_path / "plan.json", tmp_path / "new.docx"
    plan.write_text(json.dumps({"operations": [{"op": "changeText",
                     "target": {"find": "thirty days"}, "with": "forty-five days"}]}))
    args = ("redline", original, "--plan", plan, "--author", "Reviewer")
    assert invoke(capsys, *args)["preview"]
    assert not output.exists()
    assert invoke(capsys, *args, "-o", output)["verified"]
    with ZipFile(output) as package:
        xml = package.read("word/document.xml")
        assert b'Reviewer' in xml and b"forty-five days" in xml and b"w:ins" in xml
    invoke(capsys, *args, "-o", output, status=1)
    invoke(capsys, *args, "-o", original, status=1)
    assert original.read_bytes() == before
    plan.write_text('{"operations":[{"op":"changeText","mode":"Direct"}]}')
    invoke(capsys, *args, status=2)


def test_fields_and_chart(engine, tmp_path, capsys):
    data = tmp_path / "fields.json"
    data.write_text('{"CustomerName":"Acme"}')
    assert invoke(capsys, "fill", SAMPLES / "quote-template.docx", "--data", data,
                  "-o", tmp_path / "quote.docx")["verified"]
    data.write_text('{"CustomerName":"A","CustomerName":"B"}')
    invoke(capsys, "fill", SAMPLES / "quote-template.docx", "--data", data, status=2)
    csv = tmp_path / "chart.csv"
    args = ("update-chart", SAMPLES / "quarterly-review.pptx", "--data", csv)
    csv.write_text("Quarter,Revenue,Target\nQ1,41,40\nQ2,44,45\n")
    assert invoke(capsys, *args, "-o", tmp_path / "chart.pptx")["verified"]
    invoke(capsys, *args, "--chart", "absent", status=2)
    for row in ("Q1,3", "Q1,nan,3", "Q1,=A2,5"):
        csv.write_text("Quarter,Revenue,Target\n" + row)
        invoke(capsys, *args, status=2)


def test_calculation(engine, tmp_path, capsys):
    original = SAMPLES / "pricing-model.xlsx"
    original_bytes = original.read_bytes()
    output = tmp_path / "forecast.xlsx"
    with engine.open(original) as book:
        book.set_cell("Pricing", "B2", 15)
        book.set_cell("Pricing", "D6", formula="-ROUND(D5*0.1,2)")
        if not engine.capabilities().get("formulaCalculation"):
            with pytest.raises(officeagent.OfficeAgentError, match="cannot calculate"):
                book.calculate()
            assert len(book.pending) == 2
            assert invoke(capsys, "calculate", original, "-o", output, status=1)["code"] == "calculation-unavailable"
            assert not output.exists()
            return
        report = book.calculate()
        assert report.complete and not book.pending
        assert book.calculate().complete
        book.save_as(output)
    assert original.read_bytes() == original_bytes
    with ZipFile(output) as package:
        sheet = ET.fromstring(package.read("xl/worksheets/sheet1.xml"))
        assert float(sheet.find(".//{*}c[@r='D8']/{*}v").text) == 21438
    assert invoke(capsys, "calculate", output)["report"]["complete"]
    for index, formula in enumerate(("1/0", "UNLISTEDFN(2)", "D8+1")):
        bad = tmp_path / f"bad{index}.xlsx"
        with engine.open(original) as book:
            book.set_cell("Pricing", "D8", formula=formula)
            result = book.calculate()
            assert not result.complete
            book.save_as(bad)
        refused = tmp_path / "refused.xlsx"
        failure = invoke(capsys, "calculate", bad, "-o", refused, status=1)
        assert failure["code"] == "calculation-incomplete" and not refused.exists()
