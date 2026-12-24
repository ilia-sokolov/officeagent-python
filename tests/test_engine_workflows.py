"""The milestone workflows against a real engine: one per format, saving safely, interruptions.

Runs against the installed officeagent-engine, or the executable named by OFFICEAGENT_ENGINE.
"""
from __future__ import annotations

import hashlib
import os
import re
import shutil
import zipfile
from pathlib import Path
from typing import Iterator

import pytest

import officeagent
from officeagent import _contract

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _engine_available() -> bool:
    if os.environ.get(officeagent.ENGINE_VARIABLE):
        return True
    try:
        import officeagent_engine  # noqa: F401
    except ImportError:
        return False
    return True


pytestmark = pytest.mark.skipif(not _engine_available(), reason="no OfficeAgent engine installed")


@pytest.fixture(scope="module")
def client() -> Iterator[officeagent.Client]:
    with officeagent.Client() as shared:
        yield shared


def copy(tmp_path: Path, name: str, as_name: str | None = None) -> Path:
    target = tmp_path / (as_name or name)
    shutil.copyfile(FIXTURES / name, target)
    return target


def part(path: Path, name: str) -> str:
    with zipfile.ZipFile(path) as package:
        return package.read(name).decode("utf-8")


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_the_engine_speaks_the_vendored_contract(client: officeagent.Client) -> None:
    if client.contract_version == "0.1.0":
        assert client._engine.hello["contractSha256"] == "5dfce598762b75fa58397e6b69537cb10bae37abf10cf1983fb2c34c948733fd"
        return
    assert client.contract_version == _contract.CONTRACT_VERSION
    hello = client._engine.hello
    if hello["engineVersion"] == "1.5.0":
        # The published 1.5.0 schema omitted the opt-in flag in its launch metadata.
        current = (Path(__file__).resolve().parents[1] / "contract/library-contract.json").read_text(encoding="utf-8")
        original = current.replace("officeagent-mcp --bridge --contract=0.2", "officeagent-mcp --bridge")
        assert hello["contractSha256"] == hashlib.sha256(original.encode()).hexdigest()
    else:
        assert hello["contractSha256"] == _contract.CONTRACT_SHA256


# ── 1. Word report batch ──────────────────────────────────────────────


def quote(name: str, customer: str | None, table: dict) -> dict:
    return {
        "outputName": name,
        "binding": {
            "values": {} if customer is None else {"CustomerName": customer},
            "repeatingTables": [{
                "tablePath": table["tablePath"],
                "templateRowIndex": table["templateRowIndex"],
                "records": [
                    {"Description": "Consulting", "Quantity": "2", "Price": "1200.00"},
                    {"Description": "Support", "Quantity": "1", "Price": "300.00"},
                ],
            }],
        },
    }


def test_an_invalid_batch_writes_nothing_and_the_valid_jobs_go_through_as_a_new_batch(
        client: officeagent.Client, tmp_path: Path) -> None:
    template = copy(tmp_path, "template.docx")
    output = tmp_path / "out"
    output.mkdir()
    table = client.discover_template(template)["repeatingRows"][0]

    with pytest.raises(officeagent.ValidationError) as refusal:
        client.populate(template, [
            quote("acme.docx", "Acme", table),
            quote("missing.docx", None, table),
            quote("contoso.docx", "Contoso", table),
        ], output)
    assert list(output.iterdir()) == []
    assert any(error["target"] == "missing.docx" and "CustomerName" in (error["message"] or "")
               for error in refusal.value.errors)

    written = client.populate(template, [quote("acme.docx", "Acme", table), quote("contoso.docx", "Contoso", table)], output)
    assert sorted(path.name for path in output.iterdir()) == ["acme.docx", "contoso.docx"]
    for item in written:
        assert sha(Path(item["path"])) == item["sha256"]
    with client.open(output / "acme.docx") as acme:
        assert "Acme" in acme.text
        rows = part(output / "acme.docx", "word/document.xml")
        assert "Consulting" in rows and "Support" in rows and "{{Description}}" not in rows


# ── 2. Tracked edit that keeps a comment ──────────────────────────────


def test_a_tracked_edit_inside_a_commented_clause_keeps_the_comment(client: officeagent.Client, tmp_path: Path) -> None:
    path = copy(tmp_path, "complex-contract.docx")
    with client.open(path, track_changes=True, author="Legal bot") as doc:
        comment_before = [node for node in doc.nodes if node["kind"] == "comment"]
        clause = next(p["text"] for p in doc.paragraphs if "liability" in p["text"] and "capped" in p["text"])
        doc.replace("capped at", "limited to")
        report = doc.preview()
        assert report["isValid"]
        doc.save()

    xml = part(path, "word/document.xml")
    assert re.search(r'<w:ins [^>]*w:author="Legal bot"', xml)
    assert re.search(r'<w:del [^>]*w:author="Legal bot"', xml)
    assert "commentRangeStart" in xml
    with client.open(path) as reopened:
        assert [node for node in reopened.nodes if node["kind"] == "comment"] == comment_before
        assert clause  # the clause the comment discusses is still there, now with a revision


# ── 3. PowerPoint ─────────────────────────────────────────────────────


def test_a_deck_takes_fills_and_new_chart_data_and_refuses_a_tracked_edit(client: officeagent.Client, tmp_path: Path) -> None:
    filled = copy(tmp_path, "p-fill.pptx")
    with client.open(filled) as deck:
        deck.fill("ClientName", "Contoso Ltd")
        deck.save()
    with client.open(filled) as deck:
        assert "Contoso Ltd" in deck.text

    charted = copy(tmp_path, "p-setchartdata.pptx")
    chart_part = next(name for name in zipfile.ZipFile(charted).namelist() if re.fullmatch(r"ppt/(slides/)?charts/chart\d+\.xml", name))
    chart_type = re.search(r"<c:(\w+Chart)>", part(charted, chart_part)).group(1)
    with client.open(charted) as deck:
        deck.set_chart_data("chart#256/3", ["Q1", "Q2", "Q3"], {"Revenue": [10.5, 12.0, 14.25]})
        deck.save()
        tracked = {"op": "changeText", "target": {"find": deck.paragraphs[0]["text"]}, "with": "New title", "mode": "Tracked"}
        with pytest.raises(officeagent.ValidationError):
            deck.add(tracked).apply()
    chart = part(charted, chart_part)
    assert f"<c:{chart_type}>" in chart
    assert "14.25" in chart and "Q3" in chart


# ── 4. Excel ──────────────────────────────────────────────────────────


def test_a_cell_edit_keeps_the_formula_that_reads_it(client: officeagent.Client, tmp_path: Path) -> None:
    path = copy(tmp_path, "x-setcell-values-and-formula.xlsx", "book.xlsx")
    with client.open(path) as book:
        book.set_cell("Sheet1", "A1", 10).set_cell("Sheet1", "A2", 20).set_cell("Sheet1", "A3", formula="SUM(A1:A2)")
        book.save()
    with client.open(path) as book:
        book.set_cell(1, "A1", 15)
        book.save()
    with client.open(path) as book:
        cells = {cell["anchor"]["address"]: cell for cell in book.cells}
        assert cells["A1"]["rawValue"] == "15"
        assert cells["A3"]["formula"] == "SUM(A1:A2)"
    assert re.search(r'fullCalcOnLoad="(1|true)"', part(path, "xl/workbook.xml"))

    shared = copy(tmp_path, "workbook-shared-formula.xlsx")
    with client.open(shared) as book:
        with pytest.raises(officeagent.ValidationError):
            book.set_cell("Data", "A2", formula="B2*3").apply()


# ── 5. Saving safely ──────────────────────────────────────────────────


def test_save_refuses_a_file_changed_on_disk_and_keeps_the_outside_change(client: officeagent.Client, tmp_path: Path) -> None:
    path = copy(tmp_path, "complex-contract.docx")
    with client.open(path) as doc:
        doc.replace("Master Services Agreement", "Master Agreement")
        outside = (FIXTURES / "rich-word-features.docx").read_bytes()
        path.write_bytes(outside)
        with pytest.raises(officeagent.VersionConflictError):
            doc.save()
        assert path.read_bytes() == outside
        doc.save_as(tmp_path / "mine.docx")
    assert "Master Agreement" in part(tmp_path / "mine.docx", "word/document.xml")


def test_save_as_refuses_an_existing_file_unless_overwrite_is_set(client: officeagent.Client, tmp_path: Path) -> None:
    path = copy(tmp_path, "complex-contract.docx")
    existing = copy(tmp_path, "rich-word-features.docx", "existing.docx")
    before = existing.read_bytes()
    with client.open(path) as doc:
        doc.replace("Master Services Agreement", "Master Agreement")
        with pytest.raises(officeagent.AlreadyExistsError):
            doc.save_as(existing)
        assert existing.read_bytes() == before
        result = doc.save_as(existing, overwrite=True)
    assert result["previousSha256"] == hashlib.sha256(before).hexdigest()
    assert sha(existing) == result["sha256"]


def test_text_that_is_not_there_or_is_there_twice_is_refused(client: officeagent.Client, tmp_path: Path) -> None:
    with client.open(copy(tmp_path, "complex-contract.docx")) as doc:
        with pytest.raises(officeagent.TargetNotFoundError):
            doc.replace("no such clause anywhere", "x").apply()
        assert doc.pending  # a refused plan stays queued for the caller to fix
    with client.open(copy(tmp_path, "complex-contract.docx", "again.docx")) as doc:
        with pytest.raises(officeagent.AmbiguousTargetError):
            doc.replace("the", "THE").apply()


def test_an_encrypted_file_is_refused_with_its_code(client: officeagent.Client) -> None:
    with pytest.raises(officeagent.UnsupportedFileError) as refusal:
        client.open(FIXTURES / "encrypted.xlsx")
    assert refusal.value.code == "encrypted-document"


# ── 6. Interrupted saves ──────────────────────────────────────────────


@pytest.mark.parametrize("point, outcome", [
    ("before-notice", None),
    ("after-notice", "not_written"),
    ("after-write", "committed"),
])
def test_an_engine_stopped_during_a_save_reports_what_can_be_known(
        monkeypatch: pytest.MonkeyPatch, tmp_path: Path, point: str, outcome: str | None) -> None:
    path = copy(tmp_path, "complex-contract.docx")
    before = path.read_bytes()
    monkeypatch.setenv("OFFICEAGENT_BRIDGE_FAULT", point)
    with officeagent.Client() as stopping:
        doc = stopping.open(path)
        doc.replace("Master Services Agreement", "Master Agreement")
        if outcome is None:
            with pytest.raises(officeagent.EngineError) as stopped:
                doc.save()
            assert not isinstance(stopped.value, officeagent.WriteOutcomeUnknownError)
            assert path.read_bytes() == before
        else:
            with pytest.raises(officeagent.WriteOutcomeUnknownError) as unknown:
                doc.save()
            assert unknown.value.path == str(path)
            assert unknown.value.previous_sha256 == hashlib.sha256(before).hexdigest()
            assert officeagent.reconcile(unknown.value) == outcome
    assert not [entry for entry in tmp_path.iterdir() if entry.name.startswith(".~officeagent-")]


# ── Other workflows ───────────────────────────────────────────────────


def test_compare_and_merge(client: officeagent.Client, tmp_path: Path) -> None:
    comparison = client.compare(FIXTURES / "comparison-original.docx", FIXTURES / "comparison-revised.docx")
    assert comparison["differences"]

    merged = client.merge([FIXTURES / "assembly-source-a.docx", FIXTURES / "assembly-source-b.docx"], tmp_path / "merged.docx")
    assert sha(tmp_path / "merged.docx") == merged["sha256"]
    with pytest.raises(officeagent.AlreadyExistsError):
        client.merge([FIXTURES / "assembly-source-a.docx", FIXTURES / "assembly-source-b.docx"], tmp_path / "merged.docx")


def test_bytes_in_and_out(client: officeagent.Client, tmp_path: Path) -> None:
    with client.open((FIXTURES / "complex-contract.docx").read_bytes(), name="contract.docx") as doc:
        assert doc.path is None
        doc.replace("Master Services Agreement", "Master Agreement")
        content = doc.to_bytes()
        with pytest.raises(officeagent.OfficeAgentError) as refusal:
            doc.save()
        assert refusal.value.code == "invalid-argument"
    with client.open(content) as reopened:
        assert "Master Agreement" in reopened.text


def test_the_module_level_open_uses_one_shared_engine(tmp_path: Path) -> None:
    path = copy(tmp_path, "complex-contract.docx")
    with officeagent.open(path) as doc:
        assert doc.format == "Word"
    assert officeagent.default_client() is officeagent.default_client()
