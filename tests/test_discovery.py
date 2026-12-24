"""Keep both public directory configurations aligned with installable skills."""
import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def test_directory_coverage():
    groups = json.loads((ROOT / "skills.sh.json").read_text(encoding="utf-8"))["groupings"]
    listed = [name for group in groups for name in group["skills"]]
    skills = sorted((ROOT / "skills").glob("*/SKILL.md"))
    assert sorted(listed) == [path.parent.name for path in skills]
    guide = (ROOT / "docs/skills.md").read_text(encoding="utf-8")
    for path in skills:
        name = path.parent.name
        assert f"name: {name}" in path.read_text(encoding="utf-8").splitlines()
        assert f"--skill {name} --project" in guide


def test_context7_sources():
    config = json.loads((ROOT / "context7.json").read_text(encoding="utf-8"))
    roots = [ROOT / folder for folder in config["folders"]]
    assert roots and all(folder.is_dir() for folder in roots)
    for folder in ("docs/recipes", "docs/reference", "skills"):
        pages = list((ROOT / folder).rglob("*.md"))
        assert pages
        for page in pages:
            assert any(page.is_relative_to(root) for root in roots)
            assert page.name not in config["excludeFiles"]
            for parent in page.relative_to(ROOT).parents:
                assert parent.name not in config["excludeFolders"]
                assert parent.as_posix() not in config["excludeFolders"]


def test_feature_routes_and_public_downloads():
    from xml.etree import ElementTree as ET
    from zipfile import ZipFile

    docs = ROOT / "docs"
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    home = (docs / "README.md").read_text(encoding="utf-8")
    table = readme.split("## Choose by task\n\n")[1].split("\n\n[")[0]
    assert table in home and "book.calculate()" in table and "OfficeAgent.Rendering" in table
    for page in [readme, home, (docs / "llms.txt").read_text(encoding="utf-8")]:
        assert "OfficeAgent.NET/visual-review/" in page
        assert "OfficeAgent.NET/managed-edit/" in page

    entries = json.loads((docs / "recipes/tasks.json").read_text(encoding="utf-8"))["tasks"]
    native, = (task for task in entries if task["task"] == "excel-calculation")
    fallback = native["fallback"]
    assert native["requirements"] == ["officeagent>=0.2,<1", "openpyxl"]
    assert "formulas==1.3.4" in fallback["requirements"]
    for entry, name, total in [(native, "calculated.xlsx", 21438), (fallback, "forecast.xlsx", 18870)]:
        assert entry["outputs"] == ["../outputs/" + name]
        snippet, = entry["python"]
        assert f'book.save_as("{name}")' in snippet
        with ZipFile(docs / "outputs" / name) as package:
            sheet = ET.fromstring(package.read("xl/worksheets/sheet1.xml"))
            assert float(sheet.find(".//{*}c[@r='D8']/{*}v").text) == total
            assert float(sheet.find(".//{*}c[@r='B2']/{*}v").text) == 15
            assert "ROUND" in sheet.find(".//{*}c[@r='D6']/{*}f").text


def test_bridge_and_skill_discovery():
    contract = json.loads((ROOT / "contract/library-contract.json").read_text(encoding="utf-8"))
    assert contract["protocol"]["start"] == "officeagent-mcp --bridge --contract=0.2"
    assert "calculate" in contract["operations"]
    for name, term in [("xlsx-cell-edit", "Calculate supported Excel formulas"),
                       ("pptx-template-edit", "rendering"), ("docx-tracked-changes", "rendering")]:
        text = (ROOT / "skills" / name / "SKILL.md").read_text(encoding="utf-8")
        assert term in text.splitlines()[2]
        if term == "rendering":
            assert "render_preview" in text and "render_document" in text
