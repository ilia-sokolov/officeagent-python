"""Regenerate the downloadable files from the reviewed local guide code and sample data."""
import os
import officeagent
import re
import shutil
import tempfile
import urllib.request
from pathlib import Path
from unittest.mock import patch

DOCS = Path(__file__).resolve().parents[1] / "docs"


def run():
    output = DOCS / "outputs"
    output.mkdir(exist_ok=True)
    for guide, files in {
        "word-tracked-changes": ["services-agreement-reviewed.docx", "agreement-ours.docx",
                                 "agreement-theirs.docx", "agreement-redline.docx"],
        "word-templates": ["quote-northwind.docx", "quotes/Q-2026-0143.docx", "quotes/Q-2026-0144.docx"],
        "powerpoint": ["quarterly-review-q4.pptx"],
        "excel": ["pricing-model-v2.xlsx"],
        "recipes/powerpoint-chart": ["updated.pptx"],
        "redline": ["reviewed.docx"],
    }.items():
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
                    shutil.copy(DOCS / "samples/quarterly-review.pptx", work)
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
    run()
