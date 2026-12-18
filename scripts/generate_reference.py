"""Generate the searchable Python and engine references using the local client."""
import argparse
import ast
import json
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
    yield (f"Generated from library contract {officeagent.CONTRACT_VERSION} and engine {client.engine_version}. "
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


def index():
    yield "# OfficeAgent for Python"
    yield "> Local Python library for editing existing DOCX, PPTX and XLSX files. Install with pip install officeagent."
    yield "## Downloadable Markdown"
    yield ("- [Agent instructions](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/agents.md)\n"
           "- [Python API](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/reference/python.md)\n"
           "- [Plan operations](https://raw.githubusercontent.com/ilia-sokolov/officeagent-python/main/docs/reference/operations.md)")
    yield "## Installable agent skills"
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
                              ("llms.txt", index())]:
            file = DOCS / path
            expected = "\n\n".join(content).strip() + "\n"
            if args.check:
                if not file.exists() or file.read_text(encoding="utf-8") != expected:
                    sys.exit(f"Regenerate {path} with python scripts/generate_reference.py")
            else:
                file.parent.mkdir(exist_ok=True)
                file.write_text(expected, encoding="utf-8", newline="\n")
