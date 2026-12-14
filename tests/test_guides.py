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
GUIDES = sorted(path.name for path in DOCS.glob("*.md") if BLOCK.search(path.read_text(encoding="utf-8")))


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


def _scripted_model(*_args, **_kwargs):
    """Stands in for init_chat_model: reads the contract, proposes three edits, then reports."""
    from langchain_core.language_models import BaseChatModel
    from langchain_core.messages import AIMessage
    from langchain_core.outputs import ChatGeneration, ChatResult

    class Scripted(BaseChatModel):
        script: list

        @property
        def _llm_type(self) -> str:
            return "scripted"

        def bind_tools(self, tools, **kwargs):
            return self

        def _generate(self, messages, stop=None, run_manager=None, **kwargs):
            return ChatResult(generations=[ChatGeneration(message=self.script.pop(0))])

    edits = [
        {"find": "capped at the fees paid", "replace_with": "capped at twice the fees paid"},
        {"find": "continues for twelve months", "replace_with": "continues for twenty-four months"},
        {"find": "named engagement lead", "comment": "Ask for a named deputy as well."},
    ]
    return Scripted(script=[
        AIMessage(content="", tool_calls=[{"id": "read", "name": "read_document",
                                           "args": {"path": "services-agreement.docx"}}]),
        AIMessage(content="", tool_calls=[{"id": "save", "name": "save_tracked_changes", "args": {
            "path": "services-agreement.docx", "edits": edits,
            "output_path": "services-agreement-reviewed.docx"}}]),
        AIMessage(content="Saved the three changes for review."),
    ])


@pytest.mark.parametrize("guide", GUIDES)
def test_guide_runs(guide: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    if guide == "langchain.md":
        pytest.importorskip("langchain")
        import langchain.chat_models

        monkeypatch.setattr(langchain.chat_models, "init_chat_model", _scripted_model)
        monkeypatch.setattr(builtins, "input", lambda _prompt="": "y")
    monkeypatch.setattr(urllib.request, "urlretrieve", _serve_samples)
    monkeypatch.chdir(tmp_path)

    # A real module, so classes defined in a guide (pydantic models) can resolve their annotations.
    module = types.ModuleType(f"guide_{guide[:-3].replace('-', '_')}")
    monkeypatch.setitem(sys.modules, module.__name__, module)
    for number, block in enumerate(BLOCK.findall((DOCS / guide).read_text(encoding="utf-8")), start=1):
        exec(compile(block, f"{guide}, block {number}", "exec"), module.__dict__)

    if guide == "langchain.md":
        with officeagent.open("services-agreement-reviewed.docx") as doc:
            authors = [node["summary"] for node in doc.nodes if node["kind"] == "revision"]
        assert sum("Contract assistant" in author for author in authors) == 4
