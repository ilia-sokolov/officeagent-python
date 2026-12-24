"""Regenerate downloads from local guide code. Install requirements-examples.txt first."""
import argparse
import os
import officeagent
import re
import shutil
import tempfile
import urllib.request
from pathlib import Path
from unittest.mock import patch

DOCS = Path(__file__).resolve().parents[1] / "docs"


def run(*, recipes_only=False):
    output = DOCS / "outputs"
    output.mkdir(exist_ok=True)
    for guide, files in {
        "word-tracked-changes": ["services-agreement-reviewed.docx", "agreement-ours.docx",
                                 "agreement-theirs.docx", "agreement-redline.docx"],
        "word-templates": ["quote-northwind.docx", "quotes/Q-2026-0143.docx", "quotes/Q-2026-0144.docx"],
        "powerpoint": ["quarterly-review-q4.pptx"],
        "excel": ["pricing-model-v2.xlsx"],
        "recipes/powerpoint-chart": ["updated.pptx"],
        "recipes/comments": ["thread.docx"],
        "recipes/preserve-review": ["term.docx"],
        "recipes/excel-formulas": ["updated.xlsx"],
        "recipes/excel-calculation": ["calculated.xlsx", "forecast.xlsx"],
        "recipes/excel-to-powerpoint": ["from-excel.pptx"],
        "recipes/powerpoint-template": ["client.pptx"],
        "recipes/docxtpl-review": ["draft.docx", "negotiation.docx"],
        "recipes/pandas-word": ["out/proposal.docx"],
        "redline": ["reviewed.docx"],
    }.items():
        if recipes_only and not guide.startswith("recipes/"):
            continue
        if guide == "redline":
            blocks = [(DOCS / "examples/redline.py").read_text(encoding="utf-8")]
        else:
            markdown = (DOCS / f"{guide}.md").read_text(encoding="utf-8")
            blocks = re.findall(r"^```python\n(.*?)^```", markdown, re.S | re.M)
        previous = Path.cwd()
        with tempfile.TemporaryDirectory() as work:
            try:
                os.chdir(work)
                if guide.startswith("recipes/"):
                    for source in (DOCS / "samples").iterdir():
                        shutil.copy(source, work)
                scope = {}
                with patch.object(urllib.request, "urlretrieve", download), patch.object(
                    urllib.request, "urlopen", lambda url, **kw: sample(url).open("rb")
                ):
                    for block in blocks:
                        exec(compile(block, guide, "exec"), scope)
                for file in files:
                    shutil.copy(file, output / Path(file).name)
            finally:
                officeagent.default_client().close()
                os.chdir(previous)


def sample(url):
    return DOCS / "samples" / url.rsplit("/", 1)[1]


def download(url, filename):
    return shutil.copy(sample(url), filename), None


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--recipes-only", action="store_true")
    run(recipes_only=parser.parse_args().recipes_only)
