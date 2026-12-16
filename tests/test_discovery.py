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
