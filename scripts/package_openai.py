"""Build the portable OfficeAgent skills ZIP and its Git marketplace copy."""
import argparse
import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
META = ROOT / "integrations/openai"
CATALOG = ROOT / ".agents/plugins/marketplace.json"
SAMPLES = {
    "docx-compare": ["agreement-ours.docx", "agreement-theirs.docx", "expected.docx"],
    "docx-template-fill": ["quote-template.docx", "expected.docx"],
    "docx-review-comments": ["services-agreement.docx", "expected.docx"],
    "docx-tracked-changes": ["services-agreement.docx", "expected.docx"],
    "xlsx-cell-edit": ["pricing-model.xlsx", "expected.xlsx"],
    "pptx-template-edit": ["quarterly-review.pptx", "expected.pptx"],
    "excel-to-powerpoint": ["quarterly-review.pptx", "results.xlsx", "expected.pptx"],
    "csv-to-word": ["quote-template.docx", "quotes.csv",
                    "expected/Q-2026-0143.docx", "expected/Q-2026-0144.docx"],
}


def package(output):
    files = {
        "plugin.json": META / "plugin.json",
        "assets/icon.png": META / "icon.png",
        "LICENSE": ROOT / "LICENSE",
        "skills/officeagent-workflows/SKILL.md": META / "workflows.md",
    }
    groups = json.loads((ROOT / "skills.sh.json").read_text(encoding="utf-8"))["groupings"]
    for group in groups:
        for name in group["skills"]:
            base = ROOT / "skills" / name
            for path in [base / "SKILL.md", base / "scripts/edit.py", base / "assets/edits.json"]:
                files[path.relative_to(ROOT).as_posix()] = path
            # Do not sweep up a user's own documents beside the examples.
            for sample in SAMPLES[name]:
                path = base / "assets" / sample
                files[path.relative_to(ROOT).as_posix()] = path
    output.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output, "w") as archive:
        for name, path in sorted(files.items()):
            if path.resolve() != path or ".." in Path(name).parts:
                raise ValueError(f"Unexpected package path {path}")
            data = path.read_bytes()
            if path.suffix in {".md", ".py", ".json", ".csv"} or name == "LICENSE":
                data = data.replace(b"\r\n", b"\n")
            entry = ZipInfo(name)
            entry.create_system = 3  # Same ZIP metadata on Windows and Unix builds.
            entry.external_attr = 0o100644 << 16
            archive.writestr(entry, data, compress_type=ZIP_DEFLATED)


def marketplace(archive, *, write=False):
    """Keep the installable tree identical to the ZIP, without deleting extra files."""
    catalog = json.loads(CATALOG.read_text(encoding="utf-8"))
    plugin, = catalog["plugins"]
    manifest = json.loads(archive.read("plugin.json"))
    source = {"source": "local", "path": "./.agents/plugins/officeagent-skills"}
    if catalog["name"] != "officeagent" or plugin != {
        "name": manifest["name"],
        "source": source,
        "category": manifest["extensions"]["com.openai"]["interface"]["category"],
        "policy": {"installation": "AVAILABLE", "authentication": "ON_INSTALL"},
    }:
        raise ValueError("Check the OfficeAgent marketplace entry against plugin.json")
    root = ROOT / source["path"]
    expected = set(archive.namelist())
    extra = {p.relative_to(root).as_posix() for p in root.rglob("*")
             if p.is_file() or p.is_symlink()} - expected
    if extra:
        raise ValueError(f"Unexpected marketplace files: {sorted(extra)}")
    for name in sorted(expected):
        path = root / name
        if path.resolve() != path or not path.is_relative_to(root):
            raise ValueError(f"Unexpected marketplace path {path}")
        data = archive.read(name)
        if path.is_file() and path.read_bytes() == data:
            continue
        if not write:
            raise ValueError(f"Stale {name}. Run python scripts/package_openai.py --sync-marketplace")
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--sync-marketplace", action="store_true", help="Update the Git marketplace copy")
    mode.add_argument("--check-marketplace", action="store_true", help="Fail if the Git copy differs")
    args = parser.parse_args()
    destination = ROOT / "dist/officeagent-skills.zip"
    package(destination)
    print(destination)
    if args.sync_marketplace or args.check_marketplace:
        with ZipFile(destination) as archive:
            marketplace(archive, write=args.sync_marketplace)
