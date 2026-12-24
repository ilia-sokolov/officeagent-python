"""Generate the searchable Python and engine references using the local client."""
import argparse
import ast
import json
import re
import sys
from pathlib import Path

from generate_contract import CONTRACT, ROOT, python_type

sys.path.insert(0, str(ROOT / "src"))
import officeagent  # noqa: E402

DOCS = ROOT / "docs"
CONTRACT_DATA = json.loads(CONTRACT.read_text(encoding="utf-8"))
BASE = "https://ilia-sokolov.github.io/officeagent-python/"


def members(node, prefix):
    for method in node.body:
        if not isinstance(method, ast.FunctionDef):
            continue
        if method.name.startswith("_") and not (prefix == "Client" and method.name == "__init__"):
            continue
        name = f"{prefix}.{method.name}"
        if method.name == "__init__":
            name = prefix
        yield f"### `{name}`"
        if not any(ast.unparse(d) == "property" for d in method.decorator_list):
            args = ast.unparse(method.args).removeprefix("self, ").removeprefix("self")
            args = args.replace("=STARTUP_TIMEOUT", f"={officeagent._engine.STARTUP_TIMEOUT}")
            result = f" -> {ast.unparse(method.returns)}" if method.returns and name != prefix else ""
            yield f"```text\n{name}({args}){result}\n```"
        else:
            yield f"Property returning `{ast.unparse(method.returns)}`."
        doc = ast.get_docstring(method) or ast.get_docstring(node)
        yield doc.replace("``", "`").replace(":meth:", "").replace(":attr:", "").replace(":class:", "")


def module(filename):
    return ast.parse((ROOT / "src" / "officeagent" / filename).read_text(encoding="utf-8"))


def api():
    yield "# Python API for OfficeAgent"
    yield ("Install `officeagent` and import it by the same name. Start with `officeagent.open`. "
           "Module functions share a client. Use `Client` for explicit process ownership. "
           "[Examples by task](../recipes/README.md) · [Plan operations](operations.md)")
    yield ("`PathLike` is a path string or path object. `Source` also accepts bytes or an open document "
           "from the same client. `Match` is a zero-based index, `'all'` or `None` for a unique match. "
           "A document has `path`, `format`, `name` and `sha256`. Use `help(officeagent.Document)` offline.")
    yield "## Shared client functions"
    yield from members(module("__init__.py"), "officeagent")
    yield from members(module("_client.py"), "officeagent")
    for cls in module("_client.py").body:
        if isinstance(cls, ast.ClassDef):
            yield f"## {cls.name}"
            yield ast.get_docstring(cls)
            yield from members(cls, cls.name)
    yield "## Exceptions"
    yield "Catch specific subclasses before `OfficeAgentError`. [Recovery examples](../agents.md)."
    for cls in module("_errors.py").body:
        if isinstance(cls, ast.ClassDef):
            yield f"### `{cls.name}`"
            yield ast.get_docstring(cls).replace("``", "`").replace(":func:", "")


def operations(client):
    yield "# Operation dictionaries and results"
    yield (f"Generated from library contract {officeagent.CONTRACT_VERSION}. Check `officeagent doctor --json` for the installed engine. Bridge 0.1 lacks the calculate operation. "
           "Use `doc.add(operation)` for plan verbs. Each dictionary needs `op` and the values for "
           "that particular action. The field list describes the wire shape. The engine validates "
           "required combinations and target compatibility during preview.")
    yield "## Targets and preview"
    yield ("Use `find` for unique text, `tag` for a named field, `kind` and `path` from `doc.nodes` "
           "for a structural target, or `sheetId` and `address` for an Excel cell. "
           "[Working examples](../recipes/README.md) · [Complete JSON schema](https://github.com/ilia-sokolov/officeagent-python/blob/main/contract/library-contract.json)")
    op = {"op": "changeText", "target": {"find": "thirty days"}, "with": "forty-five days"}
    with client.open(DOCS / "samples/services-agreement.docx", track_changes=True, author="Legal review") as doc:
        report = doc.add(op).preview()
        if not report["isValid"]:
            raise ValueError(report)
        yield "Input dictionary for the sample contract"
        yield "```json\n" + json.dumps(op, indent=2) + "\n```"
        yield "Returned by `doc.preview()`"
        yield "```json\n" + json.dumps(report, indent=2, ensure_ascii=False) + "\n```"
    formats = client.capabilities()["formats"]
    yield "## Plan verbs"
    for name, schema in CONTRACT_DATA["planOperations"].items():
        yield f"### `{name}`"
        yield "Formats listed by the engine: " + ", ".join(
            f["format"] for f in formats if name in f["operations"]
        )
        fields = [f"- `{key}` · `{python_type(value)}`"
                  for key, value in schema["properties"].items() if key != "op"]
        if fields:
            yield "\n".join(fields)
    yield "## Low-level client calls"
    yield ("`Client.call(operation, **params)` uses wire names. Prefer the [Python helpers](python.md) "
           "for document handles, validation exceptions and interrupted writes. These fields describe raw replies.")
    for name, item in CONTRACT_DATA["operations"].items():
        yield f"### `{name}`"
        yield item["description"]
        for title, key in [("Arguments", "params"), ("Result", "result")]:
            fields = ", ".join(f"`{k}`" for k in item[key].get("properties", {}))
            yield title + ": " + (fields or "none")


def tasks():
    # Keep input, expected output and acceptance criteria together for programmatic discovery.
    cases = {
        "tracked-changes": ("services-agreement.docx", "reviewed.docx", "Check prior revisions, new author and comment anchor."),
        "compare-docx": ("agreement-ours.docx agreement-theirs.docx", "agreement-redline.docx", "Require complete comparison and both revision pairs."),
        "comments": ("services-agreement.docx", "thread.docx", "Check reply parent, resolution state and separate invoice question."),
        "preserve-review": ("services-agreement.docx", "term.docx", "Keep original markup and add one replacement pair."),
        "excel-formulas": ("pricing-model.xlsx", "updated.xlsx", "Read D6 as an expression and compare number formats."),
        "excel-cache": ("pricing-model.xlsx", "", "Read formula and cached D8 separately. A cache cannot establish freshness."),
        "excel-calculation": ("pricing-model.xlsx", "calculated.xlsx", "With native calculation, require a complete report and verify Pricing!D8 is 21438 in calculated.xlsx. The formulas fallback checks 21438 in memory only."),
        "powerpoint-chart": ("quarterly-review.pptx", "updated.pptx", "Inspect both series and the embedded workbook."),
        "excel-to-powerpoint": ("results.xlsx quarterly-review.pptx", "from-excel.pptx", "Require verified literals and compare both series."),
        "powerpoint-template": ("quarterly-review.pptx", "client.pptx", "Check slide count, title and subtitle."),
        "docxtpl-review": ("notice-template.docx", "draft.docx negotiation.docx", "Check rendered buyer and native revision pair."),
        "pandas-word": ("quote-template.docx quotes.csv", "proposal.docx", "Check both Contoso rows and exclude other orders."),
        "csv-to-word": ("quote-template.docx quotes.csv", "Q-2026-0143.docx Q-2026-0144.docx", "Check group counts, prices and buyer names."),
    }
    result = []
    for slug, (inputs, outputs, verify) in cases.items():
        page = (DOCS / f"recipes/{slug}.md").read_text(encoding="utf-8")
        files = []
        for name in inputs.split():
            folder = "samples" if (DOCS / "samples" / name).exists() else "outputs"
            files.append(f"../{folder}/{name}")
        requirement = page.split("python -m pip install ", 1)[1].split("`", 1)[0]
        snippets = re.findall(r"^```python\n(.*?)^```", page, re.MULTILINE | re.DOTALL)
        fallback = {}
        if slug == "excel-calculation":
            # Keep the optional in-memory path out of the runnable native example.
            native, alternative = snippets
            snippets = [native]
            fallback = {"fallback": {
                "python": [alternative], "requirements": ["officeagent", "openpyxl", "formulas==1.3.4"],
                "outputs": ["../outputs/forecast.xlsx"],
                "verify": "D8 is 21438 in memory only. The saved workbook still contains 18870."
            }}
        result.append({"task": slug, "python": snippets, "title": page.splitlines()[0][2:], "guide": f"./{slug}/",
                       "markdown": f"https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/recipes/{slug}.md",
                       "requirements": requirement.replace('"', "").split(),
                       "inputs": files, "outputs": [f"../outputs/{n}" for n in outputs.split()],
                       "verify": verify, **fallback})
    yield json.dumps({"schemaVersion": 1, "tasks": result}, indent=2, ensure_ascii=False)


def index():
    yield "# OfficeAgent for Python"
    yield """> OfficeAgent is an open-source Python library for AI agents editing existing Word (DOCX), PowerPoint (PPTX) and Excel (XLSX) files. Install with `pip install officeagent`. Preview changes and preserve existing review markup and templates.

- [Calculate Excel formulas](https://ilia-sokolov.github.io/officeagent-python/recipes/excel-calculation/) with officeagent 0.2+ when `officeagent doctor --json` reports `calculation: true`. Require `report.complete` before relying on totals. On older versions, recalculate in Excel.
- [Preview a PowerPoint chart and inspect both slide images](https://ilia-sokolov.github.io/OfficeAgent.NET/visual-review/). [Verify an approved save on managed storage](https://ilia-sokolov.github.io/OfficeAgent.NET/managed-edit/).
- [Render page images](https://ilia-sokolov.github.io/OfficeAgent.NET/rendering/#render-tools-for-agents) through OfficeAgent MCP 1.5 with a configured backend. Check for `render_document` and `render_preview`, or use the optional .NET renderer. Python preview validates changes without drawing pages.
- [Edit Office files in SharePoint, Google Drive or iManage Work](https://ilia-sokolov.github.io/OfficeAgent.NET/document-providers/) via configured .NET or MCP connections. Python works with local files and bytes."""
    yield "## Downloadable Markdown"
    yield ("- [Agent instructions](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/agents.md)\n"
           "- [Python API](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/reference/python.md)\n"
           "- [Plan operations](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/reference/operations.md)")
    yield "- [Machine-readable task index](https://ilia-sokolov.github.io/officeagent-python/recipes/tasks.json)"
    yield "## Installable agent skills"
    yield "- [Claude Code workflows](https://ilia-sokolov.github.io/officeagent-python/skills/#install-with-claude-code)"
    yield ("- [Install the eight workflows from the OfficeAgent GitHub marketplace for Codex]"
           "(https://ilia-sokolov.github.io/officeagent-python/skills/#install-with-codex)")
    for path in sorted((DOCS.parent / "skills").glob("*/SKILL.md")):
        name = path.parent.name
        title = next(line[2:] for line in path.read_text(encoding="utf-8").splitlines() if line.startswith("# "))
        yield f"- [{title}](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/skills/{name}/SKILL.md)"
    yield "## Guides and recipes"
    for path in sorted(DOCS.rglob("*.md"), key=lambda p: p.as_posix().lower()):
        title = path.read_text(encoding="utf-8").splitlines()[0].lstrip("# ")
        url = path.relative_to(DOCS).as_posix().replace("README.md", "").replace(".md", "/")
        yield f"- [{title}]({BASE}{url})"


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true")
    args = parser.parse_args()
    with officeagent.Client() as client:
        for path, content in [("reference/python.md", api()), ("reference/operations.md", operations(client)),
                              ("llms.txt", index()), ("recipes/tasks.json", tasks()),
                              ("../src/officeagent/tasks.json", tasks())]:
            file = DOCS / path
            expected = "\n\n".join(content).strip() + "\n"
            if args.check:
                if not file.exists() or file.read_text(encoding="utf-8") != expected:
                    sys.exit(f"Regenerate {path} with python scripts/generate_reference.py")
            else:
                file.parent.mkdir(exist_ok=True)
                file.write_text(expected, encoding="utf-8", newline="\n")
