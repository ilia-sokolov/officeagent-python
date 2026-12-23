"""Client, Document and the workflows."""
from __future__ import annotations

import base64
import hashlib
import os
from pathlib import Path
from typing import Any, Dict, Iterable, List, Mapping, NamedTuple, Optional, Sequence, Union

from ._engine import STARTUP_TIMEOUT, Engine
from ._errors import OfficeAgentError, WriteOutcomeUnknownError, refused

PathLike = Union[str, "os.PathLike[str]"]
Source = Union[PathLike, bytes, "Document"]
Match = Union[int, str, None]


def _source(source: Source, name: Optional[str] = None) -> Dict[str, Any]:
    """The wire form of a document source: a path, bytes, or an open document."""
    if isinstance(source, Document):
        return {"handle": source.handle}
    if isinstance(source, (bytes, bytearray, memoryview)):
        value: Dict[str, Any] = {"contentBase64": base64.b64encode(bytes(source)).decode("ascii")}
        if name:
            value["name"] = name
        return value
    return {"path": os.path.abspath(os.fspath(source))}


def _target(find: str, match: Match, case_sensitive: bool, whole_word: bool) -> Dict[str, Any]:
    target: Dict[str, Any] = {"find": find}
    if match is not None:
        if isinstance(match, str) and match != "all":
            raise ValueError('match must be a zero-based index or "all"')
        target["match"] = match
    if case_sensitive:
        target["caseSensitive"] = True
    if whole_word:
        target["wholeWord"] = True
    return target


class Client:
    """One engine process and the documents opened through it.

    Use it as a context manager, or call :meth:`close`. Calls are serialized, so a client can be
    shared, but they do not run in parallel: for parallel work use one client per thread.
    """

    def __init__(self, executable: Optional[PathLike] = None, *, startup_timeout: float = STARTUP_TIMEOUT) -> None:
        self._engine = Engine(Path(executable) if executable else None, startup_timeout)

    def __enter__(self) -> "Client":
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def close(self) -> None:
        """Stops the engine. Unsaved changes in open documents are discarded."""
        self._engine.close()

    @property
    def engine_version(self) -> str:
        """Version of the running executable."""
        return self._engine.hello["engineVersion"]

    @property
    def contract_version(self) -> str:
        """Version of the negotiated library contract."""
        return self._engine.hello["contractVersion"]

    def call(self, operation: str, **params: Any) -> Any:
        """Calls a contract operation directly, for anything the helpers do not cover."""
        return self._engine.request(operation, params)

    # ── Documents ─────────────────────────────────────────────────────

    def open(self, source: Union[PathLike, bytes], *, track_changes: bool = False,
             author: Optional[str] = None, name: Optional[str] = None) -> "Document":
        """Opens a .docx, .pptx or .xlsx from a path or bytes. Nothing is written.

        With ``track_changes=True``, Word edits are saved as tracked changes attributed to
        ``author``. Decks have no tracked changes and are always edited directly.
        """
        params: Dict[str, Any] = {"source": _source(source, name), "trackChanges": track_changes}
        if author is not None:
            params["author"] = author
        opened = self._engine.request("open", params)
        return Document(self, opened)

    def capabilities(self) -> Dict[str, Any]:
        """Return formats with supported operations, modes and node kinds."""
        return self._engine.request("capabilities")

    # ── Workflows ─────────────────────────────────────────────────────

    def discover_template(self, template: Source) -> Dict[str, Any]:
        """The slots, repeating rows and media slots a template offers."""
        return self._engine.request("templateDiscover", {"template": _source(template)})

    def preview_batch(self, template: Source, items: Sequence[Mapping[str, Any]], **options: Any) -> Dict[str, Any]:
        """Validates every item of a template batch and returns the preview, with its ``token``. Writes nothing."""
        return self._engine.request("templatePreview", {"template": _source(template), "batch": _batch(items, options)})

    def populate(self, template: Source, items: Sequence[Mapping[str, Any]], output_folder: PathLike, *,
                 token: Optional[Mapping[str, Any]] = None, overwrite: bool = False, **options: Any) -> List[Dict[str, Any]]:
        """Fills ``template`` once per item and writes each output into ``output_folder``.

        All or nothing: if any item is invalid, raises :class:`ValidationError` naming every
        problem and writes no file. Resubmit the valid items as a new batch. Pass the ``token``
        from :meth:`preview_batch` to refuse the commit if anything changed since the review.
        Returns one result per output, each with its ``path`` and ``sha256``.
        """
        params: Dict[str, Any] = {
            "template": _source(template),
            "batch": _batch(items, options),
            "outputFolder": os.path.abspath(os.fspath(output_folder)),
            "overwrite": overwrite,
        }
        if token is not None:
            params["token"] = dict(token)
        result = self._engine.request("templatePopulate", params)
        if not result.get("committed"):
            errors = [
                {"code": diagnostic.get("code"), "message": diagnostic.get("message"), "target": item.get("outputName")}
                for item in result.get("items", []) for diagnostic in item.get("diagnostics", [])
            ] + [
                {"code": diagnostic.get("code"), "message": diagnostic.get("message"), "target": None}
                for diagnostic in result.get("diagnostics", [])
            ]
            raise refused({"errors": errors, "items": result.get("items", [])}, "The template batch")
        return result["items"]

    def compare(self, original: Source, revised: Source, **options: Any) -> Dict[str, Any]:
        """Compares two Word documents. A complete result carries a tracked ``plan`` from original to revised."""
        params: Dict[str, Any] = {"original": _source(original), "revised": _source(revised)}
        if options:
            params["options"] = options
        return self._engine.request("compare", params)

    def merge(self, sources: Sequence[Source], output: PathLike, *, overwrite: bool = False, **options: Any) -> Dict[str, Any]:
        """Joins Word documents in order into ``output``. Previews first; refused if any source cannot merge."""
        wire = [_source(source) for source in sources]
        preview_params: Dict[str, Any] = {"sources": wire}
        if options:
            preview_params["options"] = options
        preview = self._engine.request("mergePreview", preview_params)
        if not preview.get("plan"):
            errors = [{"code": d.get("code"), "message": d.get("message"), "target": None} for d in preview.get("diagnostics", [])]
            raise refused({"errors": errors}, "The merge")
        return self._engine.request("merge", {
            "plan": preview["plan"], "sources": wire,
            "outputPath": os.path.abspath(os.fspath(output)), "overwrite": overwrite,
        })


def _batch(items: Sequence[Mapping[str, Any]], options: Mapping[str, Any]) -> Dict[str, Any]:
    batch: Dict[str, Any] = {"items": [dict(item) for item in items]}
    batch.update(options)
    return batch


class CalculationReport(NamedTuple):
    """Excel results. Skipped cells may still contain stale cached values."""
    engine: str
    cells: List[Dict[str, Any]]
    errors: List[Dict[str, Any]]
    skipped: List[Dict[str, Any]]
    circular_reference: bool
    reason: Optional[str]

    @property
    def complete(self) -> bool:
        """True only when every formula has a fresh, non-error result."""
        return not (self.errors or self.skipped or self.reason or self.circular_reference)


class Document:
    """An open document. Edits queue into one plan; :meth:`save` applies them all or none."""

    def __init__(self, client: Client, opened: Dict[str, Any]) -> None:
        self._client = client
        self.handle: str = opened["handle"]
        self.name: str = opened["name"]
        self.path: Optional[str] = opened.get("path")
        self.format: str = opened["format"]
        self.sha256: str = opened["sha256"]
        self._operations: List[Dict[str, Any]] = []
        self._inspection: Optional[Dict[str, Any]] = None
        self._closed = False

    def __enter__(self) -> "Document":
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()

    def __repr__(self) -> str:
        return f"<officeagent.Document {self.name!r} {self.format} queued={len(self._operations)}>"

    def close(self) -> None:
        """Frees the document in the engine. Unsaved changes are discarded."""
        if not self._closed and self._client._engine.running:
            self._client._engine.request("close", {"handle": self.handle})
        self._closed = True

    # ── Reading ───────────────────────────────────────────────────────

    def inspect(self, **options: Any) -> Dict[str, Any]:
        """The document's structure as the engine sees it: paragraphs, slots, tables, slides, sheets, nodes."""
        params: Dict[str, Any] = {"handle": self.handle}
        if options:
            params["options"] = options
        result = self._client._engine.request("inspect", params)
        if not options:
            self._inspection = result
        return result

    def _inspected(self) -> Dict[str, Any]:
        return self._inspection if self._inspection is not None else self.inspect()

    @property
    def text(self) -> str:
        """Join inspected paragraph text with newlines."""
        return "\n".join(paragraph.get("text", "") for paragraph in self.paragraphs)

    @property
    def paragraphs(self) -> List[Dict[str, Any]]:
        """Paragraphs with text and styleId in document order."""
        return self._inspected().get("paragraphs", [])

    @property
    def slots(self) -> List[Dict[str, Any]]:
        """Named fields. Use each tag as the key for fill()."""
        return self._inspected().get("structuralAnchors", [])

    @property
    def nodes(self) -> List[Dict[str, Any]]:
        """Structural nodes with kind, path and summary, including Word revisions and comments."""
        return self._inspected().get("nodes", [])

    @property
    def tables(self) -> List[Dict[str, Any]]:
        """Table nodes. Pass the path to fill_table or append_rows."""
        return [node for node in self.nodes if node.get("kind") in ("table", "spreadsheetTable")]

    @property
    def sheets(self) -> List[Dict[str, Any]]:
        """Excel worksheet names and IDs."""
        return self._inspected().get("worksheets", [])

    @property
    def cells(self) -> List[Dict[str, Any]]:
        """Inspected Excel cells with anchors, formatted values and formulas."""
        return self._inspected().get("cells", [])

    def find(self, pattern: str, *, case_sensitive: bool = False, whole_word: bool = False, regex: bool = False) -> List[Dict[str, Any]]:
        """Every match with its anchor and surrounding text."""
        query: Dict[str, Any] = {"pattern": pattern, "options": {"caseSensitive": case_sensitive, "wholeWord": whole_word}}
        if regex:
            query["options"]["regex"] = True
        return self._client._engine.request("find", {"handle": self.handle, "query": query})["hits"]

    # ── Queuing edits ─────────────────────────────────────────────────

    def add(self, operation: Mapping[str, Any]) -> "Document":
        """Queues any plan operation, as in the engine's wire contract."""
        self._operations.append(dict(operation))
        return self

    def replace(self, find: str, with_: str, *, match: Match = None, case_sensitive: bool = False,
                whole_word: bool = False) -> "Document":
        """Replaces text. Text found more than once is refused unless ``match`` is an index or ``"all"``."""
        return self.add({"op": "changeText", "target": _target(find, match, case_sensitive, whole_word), "with": with_})

    def delete(self, find: str, *, match: Match = None) -> "Document":
        """Queue removal of matching text. Use a zero-based match index for repeated text."""
        return self.replace(find, "", match=match)

    def comment(self, find: str, text: str, *, author: Optional[str] = None, match: Match = None) -> "Document":
        """Queue a comment on matching text. Pass the comment author explicitly."""
        operation: Dict[str, Any] = {"op": "comment", "target": _target(find, match, False, False), "text": text}
        if author:
            operation["author"] = author
        return self.add(operation)

    def insert_paragraph_after(self, find: str, text: str, *, style: Optional[str] = None, match: Match = None) -> "Document":
        """Queue a new paragraph following the paragraph containing the match."""
        operation: Dict[str, Any] = {"op": "insert", "target": _target(find, match, False, False), "position": "After", "text": text}
        if style:
            operation["styleId"] = style
        return self.add(operation)

    def fill(self, tag: str, value: str) -> "Document":
        """Fills a content control or bookmark (Word) or a named shape (PowerPoint)."""
        return self.add({"op": "fill", "target": {"tag": tag}, "value": value})

    def fill_table(self, table: Union[str, Mapping[str, Any]], rows: Iterable[Sequence[Any]]) -> "Document":
        """Replaces every row of a table, header included. ``table`` is a node path from :attr:`tables`."""
        return self.add({"op": "fillTable", "target": self._node(table), "rows": _rows(rows)})

    def append_rows(self, table: Union[str, Mapping[str, Any]], rows: Iterable[Sequence[Any]]) -> "Document":
        """Queue rows for an existing Excel table without a totals row."""
        return self.add({"op": "appendTableRows", "target": self._node(table), "rows": _rows(rows)})

    def set_cell(self, sheet: Union[int, str], address: str, value: Any = None, *, formula: Optional[str] = None) -> "Document":
        """Sets a cell's value or formula; its style is kept. ``sheet`` is a sheet id or name."""
        operation: Dict[str, Any] = {"op": "setCell", "target": {"sheetId": self._sheet_id(sheet), "address": address}}
        if formula is not None:
            operation["formula"] = formula
        else:
            operation["value"] = None if value is None else str(value)
        return self.add(operation)

    def set_chart_data(self, chart: Union[str, Mapping[str, Any]], categories: Sequence[str],
                       series: Mapping[str, Sequence[Optional[float]]]) -> "Document":
        """Replaces a native chart's data and keeps its type, colours and layout. ``series`` maps names to values."""
        return self.add({
            "op": "setChartData", "target": self._node(chart), "categories": list(categories),
            "series": [{"name": name, "values": list(values)} for name, values in series.items()],
        })

    @property
    def pending(self) -> List[Dict[str, Any]]:
        """The queued operations, not yet applied."""
        return list(self._operations)

    # ── Applying and saving ───────────────────────────────────────────

    def preview(self) -> Dict[str, Any]:
        """Validates the queued edits and reports what they would change. Writes and changes nothing."""
        outcome = self._client._engine.request("preview", {"handle": self.handle, "plan": self._plan()})
        return outcome["report"]

    def apply(self) -> Dict[str, Any]:
        """Applies the queued edits in memory, all or none, and clears the queue. Raises if refused."""
        if not self._operations:
            return {"isValid": True, "changes": []}
        outcome = self._client._engine.request("apply", {"handle": self.handle, "plan": self._plan()})
        if not outcome.get("committed"):
            raise refused(outcome.get("report") or {}, "The edit")
        self._operations.clear()
        self._inspection = None
        self.sha256 = outcome.get("sha256") or self.sha256
        return outcome["report"]

    def calculate(self) -> CalculationReport:
        """Apply queued edits and calculate Excel formula caches in memory. Inspect report.complete before saving. Skipped cells may retain stale values."""
        if self.format.lower() != "excel":
            raise ValueError("Formula calculation requires an Excel workbook.")
        if not self._client.capabilities().get("formulaCalculation"):
            raise OfficeAgentError("This engine cannot calculate formulas. Use an engine with "
                                   "bridge 0.2 and formula calculation.", code="calculation-unavailable")
        result = self._client.call("calculate", handle=self.handle, plan=self._plan())
        if not result.get("committed"):
            raise refused(result.get("report") or {}, "Calculation")
        self._operations.clear()
        self._inspection = None
        self.sha256 = result["sha256"]
        data = result["report"]["calculation"]
        cells = data["cells"]
        return CalculationReport(
            data["engine"], cells,
            [c for c in cells if str(c.get("valueKind")).lower() == "error"],
            [c for c in cells if c["outcome"].lower() != "calculated"],
            data["circularReference"], data.get("notCalculatedReason"),
        )

    def refresh(self, workbook: Source) -> Dict[str, Any]:
        """Updates the bound values, tables and charts from a workbook, in memory. Refused whole if any binding fails."""
        self.apply()
        result = self._client._engine.request("refresh", {"handle": self.handle, "workbook": _source(workbook)})
        if not result.get("committed"):
            failed = [b for b in result.get("bindings", []) if b.get("errorCode")] or result.get("bindings", [])
            errors = [{"code": b.get("errorCode") or "nothing-to-refresh", "message": b.get("error") or b.get("message") or "", "target": b.get("name")} for b in failed]
            if not errors:
                errors = [{"code": "nothing-to-refresh", "message": "The document has no data bindings.", "target": None}]
            raise refused({"errors": errors, "bindings": result.get("bindings", [])}, "The refresh")
        self._inspection = None
        return result

    def save(self) -> Dict[str, Any]:
        """Applies queued edits and saves to the current path.

        Refused with :class:`VersionConflictError` if the file changed on disk since opening or saving.
        """
        self.apply()
        return self._save({"handle": self.handle})

    def save_as(self, path: PathLike, *, overwrite: bool = False) -> Dict[str, Any]:
        """Applies queued edits and saves to ``path``; later :meth:`save` calls write there.

        An existing file is refused with :class:`AlreadyExistsError` unless ``overwrite=True``.
        """
        self.apply()
        return self._save({"handle": self.handle, "path": os.path.abspath(os.fspath(path)), "overwrite": overwrite})

    def to_bytes(self) -> bytes:
        """The document's bytes, with applied edits. Queued edits are applied first."""
        self.apply()
        content = self._client._engine.request("toBytes", {"handle": self.handle})
        return base64.b64decode(content["contentBase64"])

    def _save(self, params: Dict[str, Any]) -> Dict[str, Any]:
        result = self._client._engine.request("save", params)
        self.path = result["path"]
        return result

    def _plan(self) -> Dict[str, Any]:
        return {"operations": [dict(operation) for operation in self._operations]}

    def _node(self, node: Union[str, Mapping[str, Any]]) -> Dict[str, Any]:
        if not isinstance(node, str):
            return dict(node)
        for candidate in self.nodes:
            if candidate.get("path") == node:
                return {"kind": candidate["kind"], "path": node}
        known = ", ".join(sorted(candidate.get("path", "") for candidate in self.nodes if candidate.get("kind") in ("table", "spreadsheetTable", "chart")))
        raise ValueError(f"{node!r} is not a node of {self.name}. Tables and charts: {known or 'none'}.")

    def _sheet_id(self, sheet: Union[int, str]) -> int:
        if isinstance(sheet, int):
            return sheet
        for candidate in self.sheets:
            if candidate.get("name") == sheet:
                return int(candidate["sheetId"])
        names = ", ".join(candidate.get("name", "") for candidate in self.sheets)
        raise ValueError(f"{sheet!r} is not a sheet of {self.name}. Sheets: {names or 'none'}.")


def _rows(rows: Iterable[Sequence[Any]]) -> List[List[str]]:
    return [["" if cell is None else str(cell) for cell in row] for row in rows]


def reconcile(error: WriteOutcomeUnknownError) -> str:
    """Settles an unknown write by hashing the destination.

    Returns ``"committed"`` when the file holds the new content, ``"not_written"`` when it still
    holds what was there before (or is still absent), and ``"changed"`` when it holds neither:
    something else wrote it meanwhile, so look before doing anything.
    """
    path = Path(error.path)
    current = hashlib.sha256(path.read_bytes()).hexdigest() if path.is_file() else None
    if current == error.expected_sha256:
        return "committed"
    if current == error.previous_sha256:
        return "not_written"
    return "changed"


__all__ = ["Client", "Document", "reconcile", "OfficeAgentError"]
