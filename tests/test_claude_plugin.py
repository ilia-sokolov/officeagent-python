"""Claude distributions share the Codex workflows without copying workspace data."""
import json
from pathlib import Path
import re
import struct
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
FULL = ROOT / "plugins/officeagent-python"
REVIEW = ROOT / "integrations/anthropic/review"


def test_claude_catalog_and_skills():
    subprocess.run([sys.executable, ROOT / "scripts/package_claude.py"], check=True)
    catalog = json.loads((ROOT / ".claude-plugin/marketplace.json").read_text(encoding="utf-8"))
    entry, = catalog["plugins"]
    assert ROOT / entry["source"] == FULL
    expected = {p.name for p in (ROOT / "skills").iterdir() if (p / "SKILL.md").exists()}
    expected.add("officeagent-workflows")
    for edition in (FULL, REVIEW):
        meta = json.loads((edition / ".claude-plugin/plugin.json").read_text(encoding="utf-8"))
        assert meta["name"] == catalog["name"] == entry["name"] == "officeagent-python"
        assert meta["displayName"] == "OfficeAgent for Python"
        assert meta["privacyPolicyUrl"] == meta["repository"] + "/blob/main/PRIVACY.md"
        assert (ROOT / "PRIVACY.md").is_file()
        icon = (edition / meta["icon"]).read_bytes()
        assert icon.startswith(b"\x89PNG\r\n\x1a\n") and len(icon) < 2_000_000
        width, height = struct.unpack(">II", icon[16:24])
        assert 512 <= width == height <= 2048
        assert not {"mcpServers", "hooks", "agents"} & meta.keys()
        assert {p.parent.name for p in edition.glob("skills/*/SKILL.md")} == expected
        for name in expected:
            file = Path("skills") / name / "SKILL.md"
            body = (edition / file).read_text(encoding="utf-8")
            canonical = (ROOT / ".agents/plugins/officeagent-skills" / file).read_text(encoding="utf-8")
            if edition == REVIEW and name == "officeagent-workflows":
                assert body == (ROOT / "integrations/anthropic/workflows.md").read_text(encoding="utf-8")
                assert all(f"`{task}`" in body for task in expected - {name})
            elif edition == REVIEW and name in {"xlsx-cell-edit", "pptx-template-edit", "docx-tracked-changes"}:
                labels = json.loads((ROOT / "integrations/anthropic/directory-descriptions.json").read_text(encoding="utf-8"))
                assert body.splitlines()[2] == labels[name]
                assert body.splitlines()[:2] == canonical.splitlines()[:2]
            else:
                assert body.partition("\n---\n")[0] == canonical.partition("\n---\n")[0]
            assert f"name: {name}" in body.splitlines()
            if edition == FULL:
                assert body == canonical
                for target in re.findall(r"\]\(([^)]+)\)", body):
                    assert (edition / file.parent / target).is_file()
            else:
                assert "local" in body and "Python" in body
                assert not re.search(r"\b(mcp|server|connector|connection|cli|shell)\b", body, re.I)
                assert not re.search(r"https?://|```|\bpip\b|\bnpx\b|\binstall\b|--save|\$\{?", body, re.I)
    assert all(p.name in {"LICENSE", "plugin.json", "SKILL.md", "icon.png"}
               for p in REVIEW.rglob("*") if p.is_file())


def test_task_index():
    recipes = ROOT / "docs/recipes"
    entries = json.loads((recipes / "tasks.json").read_text(encoding="utf-8"))["tasks"]
    guides = {row["guide"] for row in entries}
    assert len(entries) == len(guides)
    assert {"./excel-calculation/", "./preserve-review/", "./powerpoint-template/"} <= guides
    for row in entries:
        slug = row["guide"].strip("./")
        page = (recipes / f"{slug}.md").read_text(encoding="utf-8")
        assert page.splitlines()[0] == "# " + row["title"]
        assert row["inputs"] and row["requirements"] and row["verify"]
        for path in row["inputs"] + row["outputs"]:
            assert (recipes / path).resolve().is_relative_to(ROOT / "docs")
            assert (recipes / path).is_file()
            assert path in page
