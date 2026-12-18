"""Check the exact portable plugin layout without installing anything into a host."""
import json
from pathlib import Path
import re
import shutil
import struct
import subprocess
import sys
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]


def test_package(tmp_path):
    for name in ("skills", "integrations", "scripts"):
        shutil.copytree(ROOT / name, tmp_path / name)
    for name in ("skills.sh.json", "LICENSE"):
        shutil.copyfile(ROOT / name, tmp_path / name)
    (tmp_path / "skills/docx-compare/assets/private.docx").write_bytes(b"not a sample")
    command = [sys.executable, tmp_path / "scripts/package_openai.py"]
    subprocess.run(command, cwd=tmp_path, check=True)
    path = tmp_path / "dist/officeagent-skills.zip"
    first = path.read_bytes()
    subprocess.run(command, cwd=tmp_path, check=True)
    assert first == path.read_bytes()
    with ZipFile(path) as package:
        names = package.namelist()
        assert package.testzip() is None
        assert len(set(names)) == len(names)
        assert not any("private" in name or "mcp.json" in name for name in names)
        manifest = json.loads(package.read("plugin.json"))
        ui = manifest["extensions"]["com.openai"]["interface"]
        assert len(ui["shortDescription"]) <= 30 and len(ui["displayName"]) <= 30
        assert len(ui["defaultPrompt"]) <= 3 and all(len(p) <= 128 for p in ui["defaultPrompt"])
        for field in ("logo", "composerIcon"):
            image = package.read(ui[field].removeprefix("./"))
            width, height = struct.unpack(">II", image[16:24])
            assert 48 <= width == height <= 4096
        expected = {p.parent.name for p in (ROOT / "skills").glob("*/SKILL.md")}
        assert {n.split("/")[1] for n in names if n.endswith("/SKILL.md")} == expected | {"officeagent-workflows"}
        for entry in names:
            if not entry.endswith("/SKILL.md"):
                continue
            instructions = package.read(entry).decode("utf-8")
            assert not re.search(r"https?://", instructions, re.IGNORECASE), entry
            for target in re.findall(r"\]\(([^)]+)\)", instructions):
                assert f"{entry.rsplit('/', 1)[0]}/{target}" in names, (entry, target)
        for skill in expected:
            assert b"## Recover safely" in package.read(f"skills/{skill}/SKILL.md")
            assert f"skills/{skill}/scripts/edit.py" in names
            assert f"skills/{skill}/assets/edits.json" in names
            assert any(n.startswith(f"skills/{skill}/assets/expected") for n in names)
