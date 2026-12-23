# Python API for OfficeAgent

Install `officeagent` and import it by the same name. Start with `officeagent.open`. Module functions share a client. Use `Client` for explicit process ownership. [Examples by task](../recipes/README.md) · [Plan operations](operations.md)

`PathLike` is a path string or path object. `Source` also accepts bytes or an open document from the same client. `Match` is a zero-based index, `'all'` or `None` for a unique match. A document has `path`, `format`, `name` and `sha256`. Use `help(officeagent.Document)` offline.

## Shared client functions

### `officeagent.default_client`

```text
officeagent.default_client() -> Client
```

The engine shared by the module-level functions, started on first use and stopped at exit.

### `officeagent.open`

```text
officeagent.open(source: Union[PathLike, bytes], *, track_changes: bool=False, author: Optional[str]=None, name: Optional[str]=None) -> Document
```

Open an existing path or bytes. Word revisions require track_changes=True. Use a context manager and explicitly save edits.

### `officeagent.discover_template`

```text
officeagent.discover_template(template: Any) -> dict
```

Inspect slots, media and repeating rows before binding values.

### `officeagent.preview_batch`

```text
officeagent.preview_batch(template: Any, items: Any, **options: Any) -> dict
```

Validate every item without writing. Check isValid, items and diagnostics before using token.

### `officeagent.populate`

```text
officeagent.populate(template: Any, items: Any, output_folder: PathLike, **options: Any) -> list
```

Write validated items to an existing folder. Pass token from preview_batch to bind the review.

### `officeagent.compare`

```text
officeagent.compare(original: Any, revised: Any, **options: Any) -> dict
```

Compare Word snapshots. Check isComplete and plan before using operations. See diagnostics on refusal.

### `officeagent.merge`

```text
officeagent.merge(sources: Any, output: PathLike, **options: Any) -> dict
```

Preview and join compatible Word sources in order. An existing output requires overwrite=True.

### `officeagent.reconcile`

```text
officeagent.reconcile(error: WriteOutcomeUnknownError) -> str
```

Settles an unknown write by hashing the destination.

Returns `"committed"` when the file holds the new content, `"not_written"` when it still
holds what was there before (or is still absent), and `"changed"` when it holds neither:
something else wrote it meanwhile, so look before doing anything.

## Client

One engine process and the documents opened through it.

Use it as a context manager, or call :meth:`close`. Calls are serialized, so a client can be
shared, but they do not run in parallel: for parallel work use one client per thread.

### `Client`

```text
Client(executable: Optional[PathLike]=None, *, startup_timeout: float=60.0)
```

One engine process and the documents opened through it.

Use it as a context manager, or call `close`. Calls are serialized, so a client can be
shared, but they do not run in parallel: for parallel work use one client per thread.

### `Client.close`

```text
Client.close() -> None
```

Stops the engine. Unsaved changes in open documents are discarded.

### `Client.engine_version`

Property returning `str`.

Version of the running executable.

### `Client.contract_version`

Property returning `str`.

Version of the negotiated library contract.

### `Client.call`

```text
Client.call(operation: str, **params: Any) -> Any
```

Calls a contract operation directly, for anything the helpers do not cover.

### `Client.open`

```text
Client.open(source: Union[PathLike, bytes], *, track_changes: bool=False, author: Optional[str]=None, name: Optional[str]=None) -> 'Document'
```

Opens a .docx, .pptx or .xlsx from a path or bytes. Nothing is written.

With `track_changes=True`, Word edits are saved as tracked changes attributed to
`author`. Decks have no tracked changes and are always edited directly.

### `Client.capabilities`

```text
Client.capabilities() -> Dict[str, Any]
```

Return formats with supported operations, modes and node kinds.

### `Client.discover_template`

```text
Client.discover_template(template: Source) -> Dict[str, Any]
```

The slots, repeating rows and media slots a template offers.

### `Client.preview_batch`

```text
Client.preview_batch(template: Source, items: Sequence[Mapping[str, Any]], **options: Any) -> Dict[str, Any]
```

Validates every item of a template batch and returns the preview, with its `token`. Writes nothing.

### `Client.populate`

```text
Client.populate(template: Source, items: Sequence[Mapping[str, Any]], output_folder: PathLike, *, token: Optional[Mapping[str, Any]]=None, overwrite: bool=False, **options: Any) -> List[Dict[str, Any]]
```

Fills `template` once per item and writes each output into `output_folder`.

All or nothing: if any item is invalid, raises `ValidationError` naming every
problem and writes no file. Resubmit the valid items as a new batch. Pass the `token`
from `preview_batch` to refuse the commit if anything changed since the review.
Returns one result per output, each with its `path` and `sha256`.

### `Client.compare`

```text
Client.compare(original: Source, revised: Source, **options: Any) -> Dict[str, Any]
```

Compares two Word documents. A complete result carries a tracked `plan` from original to revised.

### `Client.merge`

```text
Client.merge(sources: Sequence[Source], output: PathLike, *, overwrite: bool=False, **options: Any) -> Dict[str, Any]
```

Joins Word documents in order into `output`. Previews first; refused if any source cannot merge.

## CalculationReport

Excel results. Skipped cells may still contain stale cached values.

### `CalculationReport.complete`

Property returning `bool`.

True only when every formula has a fresh, non-error result.

## Document

An open document. Edits queue into one plan; :meth:`save` applies them all or none.

### `Document.close`

```text
Document.close() -> None
```

Frees the document in the engine. Unsaved changes are discarded.

### `Document.inspect`

```text
Document.inspect(**options: Any) -> Dict[str, Any]
```

The document's structure as the engine sees it: paragraphs, slots, tables, slides, sheets, nodes.

### `Document.text`

Property returning `str`.

Join inspected paragraph text with newlines.

### `Document.paragraphs`

Property returning `List[Dict[str, Any]]`.

Paragraphs with text and styleId in document order.

### `Document.slots`

Property returning `List[Dict[str, Any]]`.

Named fields. Use each tag as the key for fill().

### `Document.nodes`

Property returning `List[Dict[str, Any]]`.

Structural nodes with kind, path and summary, including Word revisions and comments.

### `Document.tables`

Property returning `List[Dict[str, Any]]`.

Table nodes. Pass the path to fill_table or append_rows.

### `Document.sheets`

Property returning `List[Dict[str, Any]]`.

Excel worksheet names and IDs.

### `Document.cells`

Property returning `List[Dict[str, Any]]`.

Inspected Excel cells with anchors, formatted values and formulas.

### `Document.find`

```text
Document.find(pattern: str, *, case_sensitive: bool=False, whole_word: bool=False, regex: bool=False) -> List[Dict[str, Any]]
```

Every match with its anchor and surrounding text.

### `Document.add`

```text
Document.add(operation: Mapping[str, Any]) -> 'Document'
```

Queues any plan operation, as in the engine's wire contract.

### `Document.replace`

```text
Document.replace(find: str, with_: str, *, match: Match=None, case_sensitive: bool=False, whole_word: bool=False) -> 'Document'
```

Replaces text. Text found more than once is refused unless `match` is an index or `"all"`.

### `Document.delete`

```text
Document.delete(find: str, *, match: Match=None) -> 'Document'
```

Queue removal of matching text. Use a zero-based match index for repeated text.

### `Document.comment`

```text
Document.comment(find: str, text: str, *, author: Optional[str]=None, match: Match=None) -> 'Document'
```

Queue a comment on matching text. Pass the comment author explicitly.

### `Document.insert_paragraph_after`

```text
Document.insert_paragraph_after(find: str, text: str, *, style: Optional[str]=None, match: Match=None) -> 'Document'
```

Queue a new paragraph following the paragraph containing the match.

### `Document.fill`

```text
Document.fill(tag: str, value: str) -> 'Document'
```

Fills a content control or bookmark (Word) or a named shape (PowerPoint).

### `Document.fill_table`

```text
Document.fill_table(table: Union[str, Mapping[str, Any]], rows: Iterable[Sequence[Any]]) -> 'Document'
```

Replaces every row of a table, header included. `table` is a node path from `tables`.

### `Document.append_rows`

```text
Document.append_rows(table: Union[str, Mapping[str, Any]], rows: Iterable[Sequence[Any]]) -> 'Document'
```

Queue rows for an existing Excel table without a totals row.

### `Document.set_cell`

```text
Document.set_cell(sheet: Union[int, str], address: str, value: Any=None, *, formula: Optional[str]=None) -> 'Document'
```

Sets a cell's value or formula; its style is kept. `sheet` is a sheet id or name.

### `Document.set_chart_data`

```text
Document.set_chart_data(chart: Union[str, Mapping[str, Any]], categories: Sequence[str], series: Mapping[str, Sequence[Optional[float]]]) -> 'Document'
```

Replaces a native chart's data and keeps its type, colours and layout. `series` maps names to values.

### `Document.pending`

Property returning `List[Dict[str, Any]]`.

The queued operations, not yet applied.

### `Document.preview`

```text
Document.preview() -> Dict[str, Any]
```

Validates the queued edits and reports what they would change. Writes and changes nothing.

### `Document.apply`

```text
Document.apply() -> Dict[str, Any]
```

Applies the queued edits in memory, all or none, and clears the queue. Raises if refused.

### `Document.calculate`

```text
Document.calculate() -> CalculationReport
```

Apply queued edits and calculate Excel formula caches in memory. Inspect report.complete before saving. Skipped cells may retain stale values.

### `Document.refresh`

```text
Document.refresh(workbook: Source) -> Dict[str, Any]
```

Updates the bound values, tables and charts from a workbook, in memory. Refused whole if any binding fails.

### `Document.save`

```text
Document.save() -> Dict[str, Any]
```

Applies queued edits and saves to the current path.

Refused with `VersionConflictError` if the file changed on disk since opening or saving.

### `Document.save_as`

```text
Document.save_as(path: PathLike, *, overwrite: bool=False) -> Dict[str, Any]
```

Applies queued edits and saves to `path`; later `save` calls write there.

An existing file is refused with `AlreadyExistsError` unless `overwrite=True`.

### `Document.to_bytes`

```text
Document.to_bytes() -> bytes
```

The document's bytes, with applied edits. Queued edits are applied first.

## Exceptions

Catch specific subclasses before `OfficeAgentError`. [Recovery examples](../agents.md).

### `OfficeAgentError`

Base class of everything this package raises.

### `ValidationError`

The engine refused a plan. Nothing was changed or written.

`errors` lists every problem, each a dict with the wire `code`, a `message` and, where
the engine knows it, the `target` it concerns.

### `AmbiguousTargetError`

The text to change was found more than once. Pass `match` with the index you mean, or `"all"`.

### `TargetNotFoundError`

The text or field to change is not in the document.

### `UnsupportedFileError`

Not a readable Word, PowerPoint or Excel file, or one the engine refuses (encrypted, macro-enabled).

### `VersionConflictError`

The file changed on disk after it was opened. Nothing was written; open it again and re-apply.

### `AlreadyExistsError`

The destination exists. Nothing was written; choose another path or pass `overwrite=True`.

### `WriteOutcomeUnknownError`

The engine stopped after it started writing and before it confirmed the write.

The file at `path` may hold the new content (`expected_sha256`), the old content
(`previous_sha256`, None when there was no file), or something else written meanwhile.
Call `officeagent.reconcile` before retrying.

### `EngineError`

The engine could not be started, stopped unexpectedly, or failed internally. Nothing was written.

### `EngineVersionMismatch`

The installed engine speaks a contract this version of the package does not accept.
