"""Build the portable OfficeAgent skills ZIP from an explicit inventory."""
import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
META = ROOT / "integrations/openai"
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


if __name__ == "__main__":
    destination = ROOT / "dist/officeagent-skills.zip"
    package(destination)
    print(destination)
