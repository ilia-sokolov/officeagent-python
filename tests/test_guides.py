"""Runs the Python in each guide under docs/, block by block, against the sample files.

Each guide runs in an empty folder. Its downloads are served from docs/samples, and the
LangChain guide's model is replaced by a scripted one, so nothing goes over the network.
"""
from __future__ import annotations

import builtins
import os
import re
import shutil
import sys
import types
import urllib.request
from pathlib import Path

import pytest

import officeagent

DOCS = Path(__file__).resolve().parent.parent / "docs"
SAMPLES = DOCS / "samples"
BLOCK = re.compile(r"^```python\n(.*?)^```", re.MULTILINE | re.DOTALL)
GUIDES = [path.relative_to(DOCS).as_posix() for path in sorted(DOCS.rglob("*.md"))
          if BLOCK.search(path.read_text(encoding="utf-8"))]
GUIDES.append("../README.md")


def _engine_available() -> bool:
    if os.environ.get(officeagent.ENGINE_VARIABLE):
        return True
    try:
        import officeagent_engine  # noqa: F401
    except ImportError:
        return False
    return True


pytestmark = pytest.mark.skipif(not _engine_available(), reason="no OfficeAgent engine installed")


def _serve_samples(url: str, filename: str):
    shutil.copy(SAMPLES / url.rsplit("/", 1)[1], filename)
    return filename, None


EDITS = [
    {"find": "capped at the fees paid", "replace_with": "capped at twice the fees paid"},
    {"find": "continues for twelve months", "replace_with": "continues for twenty-four months"},
    {"find": "named engagement lead", "comment": "Ask for a named deputy as well."},
]


class Scripted:
    def __init__(self, edits=EDITS):
        self.edits = edits

    def bind_tools(self, tools):
        assert [tool.__name__ for tool in tools] == ["Proposal"]
        return self

    def invoke(self, messages):
        assert "Master Services Agreement" in messages[1][1]
        return types.SimpleNamespace(tool_calls=[{"name": "Proposal", "args": {"edits": self.edits}}])


def execute(guide, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(urllib.request, "urlretrieve", _serve_samples)
    monkeypatch.setattr(urllib.request, "urlopen", lambda url, **kw: (SAMPLES / url.split("/")[-1]).open("rb"))
    monkeypatch.setattr(builtins, "input", lambda prompt: "y")
    if guide == "integrations.md":
        pytest.importorskip("pandas")
        openai = pytest.importorskip("openai")
        monkeypatch.setenv("OPENAI_MODEL", "test")

        def parse(**args):
            assert "undisputed invoice" in args["input"][1]["content"]
            return types.SimpleNamespace(output_parsed=args["text_format"](text="Is payment due on receipt?"))

        monkeypatch.setattr(openai, "OpenAI", lambda: types.SimpleNamespace(responses=types.SimpleNamespace(parse=parse)))
    if guide == "langchain.md":
        pytest.importorskip("langchain")
        import langchain.chat_models
        monkeypatch.setenv("REVIEW_MODEL", "test")
        monkeypatch.setattr(langchain.chat_models, "init_chat_model", lambda name: Scripted())
    if guide.startswith("recipes/") or guide in {"agents.md", "integrations.md"}:
        for path in [*SAMPLES.glob("*"), DOCS / "outputs/agreement-ours.docx", DOCS / "outputs/agreement-theirs.docx"]:
            shutil.copy(path, path.name)
    module = types.ModuleType("example")
    monkeypatch.setitem(sys.modules, module.__name__, module)
    blocks = BLOCK.findall((DOCS / guide).read_text(encoding="utf-8"))
    assert blocks
    for number, block in enumerate(blocks, start=1):
        exec(compile(block, f"{guide}, block {number}", "exec"), module.__dict__)
    return module


def summaries(path):
    with officeagent.open(path) as doc:
        return [n["summary"] for n in doc.nodes if n["kind"] in {"revision", "comment"}]


@pytest.mark.parametrize("guide", GUIDES)
def test_guide_runs(guide, tmp_path, monkeypatch):
    execute(guide, tmp_path, monkeypatch)
    if guide in {"../README.md", "recipes/tracked-changes.md"}:
        assert (DOCS / "examples/redline.py").read_text().strip() in (DOCS / guide).read_text(encoding="utf-8")
        nodes = summaries("reviewed.docx")
        assert sum("by Legal review" in n for n in nodes) == 2
        assert any("45 days?" in n for n in nodes)
        assert any("Priya Raman" in n for n in nodes)
        assert sum("by OfficeAgent" in n for n in nodes) == 2
    elif guide == "integrations.md":
        assert Path("updated.pptx").exists()
        assert any("Review assistant" in n for n in summaries("question.docx"))
    elif guide == "langchain.md":
        assert sum("Contract assistant" in n for n in summaries("assistant-review.docx")) == 5
    elif guide == "word-tracked-changes.md":
        nodes = summaries("services-agreement-reviewed.docx")
        assert any("reply to comment#1" in n for n in nodes)
        assert any("(resolved)" in n for n in nodes)
        assert not any("by OfficeAgent" in n for n in nodes)
        assert any("twenty-four" in n for n in nodes)
        assert sum("Northwind legal" in n for n in summaries("agreement-redline.docx")) == 4
    elif guide in {"word-templates.md", "recipes/csv-to-word.md"}:
        for number, name in [(143, "Implementation"), (144, "Fabrikam")]:
            with officeagent.open(f"quotes/Q-2026-0{number}.docx") as doc:
                assert name in doc.text and "{{" not in doc.text
        if guide == "word-templates.md":
            assert not Path("quotes/Q-2026-0145.docx").exists()
            assert not Path("quotes/Q-2026-0146.docx").exists()
            with officeagent.open("quote-northwind.docx") as doc:
                assert "Design workshop" in doc.text and "{{" not in doc.text
    elif guide == "powerpoint.md":
        with officeagent.open("quarterly-review-q4.pptx") as deck:
            assert len([n for n in deck.nodes if n["kind"] == "slide"]) == 4
    elif guide == "excel.md":
        with officeagent.open("pricing-model-v2.xlsx") as book:
            cells = {c["anchor"]["address"]: c for c in book.cells}
            assert cells["B2"]["formattedValue"] == "15"
            assert cells["D6"]["formula"] == "-ROUND(D5*0.1,2)"


def test_approval_is_bound_to_source_and_action(tmp_path, monkeypatch):
    module = execute("langchain.md", tmp_path, monkeypatch)
    output = Path("other.docx")
    source = module.source
    for bad in [{}, {"comment": " "}, {"replace_with": ""}, {"comment": "x", "replace_with": "y"}]:
        with pytest.raises(ValueError):
            module.review(Scripted([{"find": "Agreement", **bad}]), source, output, input)
    assert "Declined" in module.review(Scripted(), source, output, lambda _: "n")
    assert "Refused" in module.review(Scripted([{"find": "absent", "comment": "why?"}]), source, output, input)

    def change_file(_):
        with officeagent.open(source) as doc:
            doc.replace("Northwind Traders Ltd", "Someone else").save()
        return "y"

    assert "source changed" in module.review(Scripted(), source, output, change_file)
    assert not output.exists()


def test_interrupted_approval_does_not_report_failure_as_certain(tmp_path, monkeypatch):
    module = execute("langchain.md", tmp_path, monkeypatch)

    def interrupted(self, path):
        raise officeagent.WriteOutcomeUnknownError("interrupted", str(path), "hash", None)

    monkeypatch.setattr(officeagent.Document, "save_as", interrupted)
    assert "not_written" in module.review(Scripted(), module.source, Path("new.docx"), input)


def test_comparison_refuses_incomplete_input(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    shutil.copy(SAMPLES / "services-agreement.docx", "agreement-ours.docx")
    shutil.copy(DOCS / "outputs/agreement-theirs.docx", "agreement-theirs.docx")
    code, = BLOCK.findall((DOCS / "recipes/compare-docx.md").read_text(encoding="utf-8"))
    with pytest.raises(ValueError, match="unsupported-existing-revisions"):
        exec(code, {})
    assert not Path("agreement-redline.docx").exists()


def test_stale_comparison_cannot_be_applied_to_changed_copy(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    for name in ("agreement-ours.docx", "agreement-theirs.docx"):
        shutil.copy(DOCS / "outputs" / name, name)
    prior = officeagent.compare("agreement-ours.docx", "agreement-theirs.docx")
    assert prior["isComplete"] and prior["plan"]
    with officeagent.open("agreement-ours.docx") as doc:
        doc.replace("thirty days", "ninety days").save()
    monkeypatch.setattr(officeagent, "compare", lambda *_: prior)
    code, = BLOCK.findall((DOCS / "recipes/compare-docx.md").read_text(encoding="utf-8"))
    with pytest.raises(ValueError, match="Compare the current original again"):
        exec(code, {})
    assert not Path("agreement-redline.docx").exists()
