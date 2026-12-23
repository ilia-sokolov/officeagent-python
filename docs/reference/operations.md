# Operation dictionaries and results

Generated from library contract 0.2.0. Check `officeagent doctor --json` for the installed engine. Bridge 0.1 lacks the calculate operation. Use `doc.add(operation)` for plan verbs. Each dictionary needs `op` and the values for that particular action. The field list describes the wire shape. The engine validates required combinations and target compatibility during preview.

## Targets and preview

Use `find` for unique text, `tag` for a named field, `kind` and `path` from `doc.nodes` for a structural target, or `sheetId` and `address` for an Excel cell. [Working examples](../recipes/README.md) · [Complete JSON schema](https://github.com/ilia-sokolov/officeagent-python/blob/main/contract/library-contract.json)

Input dictionary for the sample contract

```json
{
  "op": "changeText",
  "target": {
    "find": "thirty days"
  },
  "with": "forty-five days"
}
```

Returned by `doc.preview()`

```json
{
  "isValid": true,
  "changes": [
    {
      "target": {
        "$anchor": "textSpan",
        "paraId": "w14:3E1D185B",
        "expect": "thirty days",
        "occurrence": 0,
        "id": ""
      },
      "verb": "changeText",
      "before": "thirty days",
      "after": "forty-five days",
      "context": "… each undisputed invoice within thirty days of receipt. Interest accrues on…",
      "blastRadius": 1,
      "capability": "Deterministic",
      "warning": null
    }
  ],
  "errors": [],
  "calculation": null
}
```

## Plan verbs

### `animate`

Formats listed by the engine: PowerPoint

- `effect` · `str`
- `kind` · `Literal['Entrance', 'Exit']`
- `trigger` · `Literal['OnClick', 'WithPrevious', 'AfterPrevious']`
- `durationMs` · `Optional[int]`
- `delayMs` · `Optional[int]`
- `target` · `Any`

### `appendTableRows`

Formats listed by the engine: Excel

- `rows` · `List[List[str]]`
- `target` · `Any`

### `backgroundImage`

Formats listed by the engine: PowerPoint, Word

- `base64Bytes` · `Optional[str]`
- `imageConnectionId` · `Optional[str]`
- `imageDocumentId` · `Optional[str]`
- `imageType` · `str`
- `opacity` · `Optional[float]`
- `scope` · `Optional[str]`
- `target` · `Any`

### `bindData`

Formats listed by the engine: PowerPoint, Word

- `source` · `str`
- `target` · `Any`

### `changeText`

Formats listed by the engine: PowerPoint, Word

- `with` · `str`
- `withMarked` · `Optional[str]`
- `mode` · `Literal['Tracked', 'Direct']`
- `granularity` · `Literal['Span', 'Minimal']`
- `target` · `Any`

### `clearStyles`

Formats listed by the engine: PowerPoint, Word

- `scope` · `str`
- `target` · `Any`

### `comment`

Formats listed by the engine: Excel, PowerPoint, Word

- `text` · `str`
- `author` · `str`
- `initials` · `str`
- `action` · `Literal['Add', 'Resolve', 'Reply', 'Remove']`
- `target` · `Any`

### `copyStyles`

Formats listed by the engine: PowerPoint, Word

- `source` · `Any`
- `scope` · `str`
- `target` · `Any`

### `defineStyle`

Formats listed by the engine: Word

- `styleId` · `str`
- `name` · `Optional[str]`
- `type` · `str`
- `basedOn` · `Optional[str]`
- `next` · `Optional[str]`
- `outlineLevel` · `Optional[int]`
- `quick` · `bool`
- `fontFamily` · `Optional[str]`
- `sizeHalfPoints` · `Optional[int]`
- `bold` · `Optional[bool]`
- `italic` · `Optional[bool]`
- `underline` · `Optional[bool]`
- `highlight` · `Optional[str]`
- `color` · `Optional[str]`
- `alignment` · `Optional[str]`
- `indentLeftTwips` · `Optional[int]`
- `indentRightTwips` · `Optional[int]`
- `indentFirstLineTwips` · `Optional[int]`
- `spacingBeforeTwips` · `Optional[int]`
- `spacingAfterTwips` · `Optional[int]`
- `borderStyle` · `Optional[str]`
- `borderSizeEighths` · `Optional[int]`
- `borderColor` · `Optional[str]`
- `borderEdges` · `Optional[str]`
- `target` · `Any`

### `duplicateSlide`

Formats listed by the engine: PowerPoint

- `position` · `Literal['Start', 'End', 'Before', 'After']`
- `relativeTo` · `Optional[str]`
- `target` · `Any`

### `fill`

Formats listed by the engine: PowerPoint, Word

- `value` · `str`
- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `fillTable`

Formats listed by the engine: PowerPoint, Word

- `rows` · `List[List[str]]`
- `target` · `Any`

### `format`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `styleId` · `Optional[str]`
- `fontFamily` · `Optional[str]`
- `sizeHalfPoints` · `Optional[int]`
- `bold` · `Optional[bool]`
- `italic` · `Optional[bool]`
- `underline` · `Optional[bool]`
- `highlight` · `Optional[str]`
- `color` · `Optional[str]`
- `alignment` · `Optional[str]`
- `indentLeftTwips` · `Optional[int]`
- `indentRightTwips` · `Optional[int]`
- `indentFirstLineTwips` · `Optional[int]`
- `spacingBeforeTwips` · `Optional[int]`
- `spacingAfterTwips` · `Optional[int]`
- `borderStyle` · `Optional[str]`
- `borderSizeEighths` · `Optional[int]`
- `borderColor` · `Optional[str]`
- `widthPx` · `Optional[int]`
- `heightPx` · `Optional[int]`
- `xPx` · `Optional[int]`
- `yPx` · `Optional[int]`
- `fillColor` · `Optional[str]`
- `lineColor` · `Optional[str]`
- `lineWidthPx` · `Optional[int]`
- `columnWidthsPx` · `Optional[List[int]]`
- `listStyle` · `Optional[str]`
- `listLevel` · `Optional[int]`
- `listId` · `Optional[int]`
- `numberingId` · `Optional[int]`
- `borderEdges` · `Optional[str]`
- `pageBreakBefore` · `Optional[bool]`
- `verticalAlignment` · `Optional[str]`
- `target` · `Any`

### `headerFooter`

Formats listed by the engine: PowerPoint, Word

- `footer` · `Optional[str]`
- `showFooter` · `Optional[bool]`
- `showSlideNumber` · `Optional[bool]`
- `showDateTime` · `Optional[bool]`
- `dateTime` · `Optional[str]`
- `header` · `Optional[str]`
- `showPageNumber` · `Optional[bool]`
- `differentFirstPage` · `Optional[bool]`
- `scope` · `Optional[str]`
- `alignment` · `Optional[str]`
- `target` · `Any`

### `insert`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `position` · `Literal['Before', 'After']`
- `text` · `Optional[str]`
- `styleId` · `Optional[str]`
- `level` · `Optional[int]`
- `target` · `Any`

### `insertBreak`

Formats listed by the engine: Word

- `kind` · `Literal['Page', 'Column', 'SectionNextPage', 'SectionContinuous', 'SectionEvenPage', 'SectionOddPage']`
- `position` · `Literal['Before', 'After']`
- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `insertChart`

Formats listed by the engine: PowerPoint

- `kind` · `Literal['ClusteredColumn', 'Bar', 'Line', 'Pie']`
- `categories` · `List[str]`
- `series` · `List[Dict[str, Any]]`
- `title` · `Optional[str]`
- `showLegend` · `bool`
- `description` · `str`
- `xPx` · `int`
- `yPx` · `int`
- `widthPx` · `int`
- `heightPx` · `int`
- `target` · `Any`

### `insertImage`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `base64Bytes` · `Optional[str]`
- `imageConnectionId` · `Optional[str]`
- `imageDocumentId` · `Optional[str]`
- `imageType` · `str`
- `widthPx` · `int`
- `heightPx` · `int`
- `position` · `Literal['Before', 'After']`
- `altText` · `Optional[str]`
- `target` · `Any`

### `insertMedia`

Formats listed by the engine: PowerPoint

- `kind` · `Literal['Video', 'Audio']`
- `base64Bytes` · `Optional[str]`
- `mediaConnectionId` · `Optional[str]`
- `mediaDocumentId` · `Optional[str]`
- `mediaType` · `str`
- `posterBase64` · `Optional[str]`
- `xPx` · `Optional[int]`
- `yPx` · `Optional[int]`
- `widthPx` · `int`
- `heightPx` · `int`
- `altText` · `Optional[str]`
- `target` · `Any`

### `insertParagraphs`

Formats listed by the engine: Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `position` · `Literal['Before', 'After']`
- `paragraphs` · `List[Dict[str, Any]]`
- `target` · `Any`

### `insertShape`

Formats listed by the engine: PowerPoint

- `text` · `List[str]`
- `xPx` · `Optional[int]`
- `yPx` · `Optional[int]`
- `widthPx` · `int`
- `heightPx` · `int`
- `target` · `Any`

### `insertSlide`

Formats listed by the engine: PowerPoint

- `position` · `Literal['Start', 'End', 'Before', 'After']`
- `slide` · `Dict[str, Any]`
- `target` · `Any`

### `insertTable`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `position` · `Literal['Before', 'After']`
- `table` · `Dict[str, Any]`
- `target` · `Any`

### `insertTableColumns`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `columns` · `List[List[str]]`
- `position` · `Literal['End', 'Start', 'Before', 'After']`
- `columnIndex` · `int`
- `target` · `Any`

### `insertTableRows`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `rows` · `List[List[str]]`
- `position` · `Literal['End', 'Start', 'Before', 'After']`
- `rowIndex` · `int`
- `target` · `Any`

### `link`

Formats listed by the engine: Word

- `url` · `str`
- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `mergeTableCells`

Formats listed by the engine: Word

- `columnSpan` · `int`
- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `moveSlide`

Formats listed by the engine: PowerPoint

- `position` · `Literal['Start', 'End', 'Before', 'After']`
- `relativeTo` · `Optional[str]`
- `target` · `Any`

### `note`

Formats listed by the engine: Word

- `kind` · `Literal['Footnote', 'Endnote']`
- `action` · `Literal['Add', 'Update', 'Remove']`
- `text` · `str`
- `styleId` · `Optional[str]`
- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `pageSetup`

Formats listed by the engine: Word

- `paperSize` · `Optional[str]`
- `pageWidthTwips` · `Optional[int]`
- `pageHeightTwips` · `Optional[int]`
- `orientation` · `Optional[Literal['Portrait', 'Landscape']]`
- `marginTopTwips` · `Optional[int]`
- `marginBottomTwips` · `Optional[int]`
- `marginLeftTwips` · `Optional[int]`
- `marginRightTwips` · `Optional[int]`
- `headerDistanceTwips` · `Optional[int]`
- `footerDistanceTwips` · `Optional[int]`
- `gutterTwips` · `Optional[int]`
- `target` · `Any`

### `removeImage`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `removeParagraph`

Formats listed by the engine: Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `removeShape`

Formats listed by the engine: PowerPoint

- `target` · `Any`

### `removeSlide`

Formats listed by the engine: PowerPoint

- `target` · `Any`

### `removeTable`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `target` · `Any`

### `removeTableColumns`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `columnIndices` · `List[int]`
- `target` · `Any`

### `removeTableRows`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `rowIndices` · `List[int]`
- `onlyIfEmpty` · `bool`
- `target` · `Any`

### `repeatTableRow`

Formats listed by the engine: Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `templateRowIndex` · `int`
- `records` · `List[Dict[str, Any]]`
- `missingValueBehavior` · `Literal['Fail', 'Ignore', 'Empty']`
- `rejectUnknownValues` · `bool`
- `target` · `Any`

### `replaceImage`

Formats listed by the engine: PowerPoint, Word

- `mode` · `Optional[Literal['Tracked', 'Direct']]`
- `base64Bytes` · `Optional[str]`
- `imageConnectionId` · `Optional[str]`
- `imageDocumentId` · `Optional[str]`
- `imageType` · `str`
- `fit` · `Literal['Cover', 'Contain']`
- `description` · `Optional[str]`
- `target` · `Any`

### `revision`

Formats listed by the engine: Word

- `action` · `Literal['Accept', 'Reject']`
- `target` · `Any`

### `section`

Formats listed by the engine: PowerPoint

- `action` · `Literal['Add', 'Rename', 'Remove']`
- `name` · `str`
- `target` · `Any`

### `setCell`

Formats listed by the engine: Excel

- `value` · `Optional[str]`
- `formula` · `Optional[str]`
- `valueKind` · `Literal['Auto', 'String', 'Number', 'Boolean']`
- `target` · `Any`

### `setChartData`

Formats listed by the engine: PowerPoint

- `categories` · `List[str]`
- `series` · `List[Dict[str, Any]]`
- `target` · `Any`

### `setProperty`

Formats listed by the engine: Excel, PowerPoint, Word

- `name` · `str`
- `value` · `Optional[str]`
- `target` · `Any`

### `transition`

Formats listed by the engine: PowerPoint

- `effect` · `str`
- `direction` · `Optional[str]`
- `durationMs` · `Optional[int]`
- `advanceOnClick` · `Optional[bool]`
- `advanceAfterMs` · `Optional[int]`
- `target` · `Any`

### `updateChart`

Formats listed by the engine: PowerPoint

- `kind` · `Literal['ClusteredColumn', 'Bar', 'Line', 'Pie']`
- `categories` · `List[str]`
- `series` · `List[Dict[str, Any]]`
- `title` · `Optional[str]`
- `showLegend` · `bool`
- `description` · `str`
- `target` · `Any`

## Low-level client calls

`Client.call(operation, **params)` uses wire names. Prefer the [Python helpers](python.md) for document handles, validation exceptions and interrupted writes. These fields describe raw replies.

### `apply`

Applies a plan to the open document in memory. All or nothing: a refused plan changes nothing. Call save to write the file.

Arguments: `handle`, `plan`

Result: `committed`, `report`, `receipt`, `sha256`

### `calculate`

Apply an Excel plan (possibly empty) and calculate supported formulas in memory. Inspect calculation for skipped cells and errors before saving.

Arguments: `handle`, `plan`

Result: `committed`, `report`, `receipt`, `sha256`

### `capabilities`

Describes the formats, operations and change modes this engine supports.

Arguments: none

Result: `contracts`, `formats`, `limits`, `renderingAvailable`, `formulaCalculation`, `connections`, `requiresInspection`

### `close`

Frees a document handle. Unsaved changes are discarded.

Arguments: `handle`

Result: `closed`

### `compare`

Compares two Word documents and returns their differences, with a tracked plan that turns the original into the revised one when the comparison is complete.

Arguments: `original`, `revised`, `options`

Result: `isComplete`, `originalSha256`, `revisedSha256`, `differences`, `diagnostics`, `coverage`, `plan`

### `find`

Finds text in the document and returns each hit with its anchor and context.

Arguments: `handle`, `query`

Result: `hits`

### `hello`

Returns the engine and contract versions. Call it first; a client refuses an engine outside the range it accepts.

Arguments: `client`, `clientVersion`

Result: `engineVersion`, `contractVersion`, `contractSha256`, `platform`, `formats`

### `inspect`

Returns the document's structure: paragraphs, slots, tables, slides, sheets and anchors.

Arguments: `handle`, `options`

Result: `format`, `snapshot`, `outline`, `styles`, `anchors`, `paragraphs`, `structuralAnchors`, `nodes`, `worksheets`, `cells`, `definedNames`, `layouts`

### `merge`

Joins Word documents in the order the merge plan was previewed with, and writes the result. Refused if any source changed since the preview.

Arguments: `plan`, `sources`, `outputPath`, `overwrite`

Result: `path`, `sha256`, `previousSha256`, `size`, `writeOutcome`

### `mergePreview`

Previews joining Word documents in order into one, and returns a hash-bound merge plan. Writes nothing.

Arguments: `sources`, `options`

Result: `isValid`, `plan`, `sources`, `diagnostics`

### `open`

Opens a document from a local path or from base64 bytes and returns a handle. Nothing is written.

Arguments: `source`, `trackChanges`, `author`

Result: `handle`, `name`, `path`, `format`, `sha256`, `size`

### `preview`

Validates a plan against the document and reports what it would change. Writes nothing, changes nothing.

Arguments: `handle`, `plan`

Result: `committed`, `report`, `receipt`, `sha256`

### `refresh`

Updates a Word report or PowerPoint deck in memory from the cells its bindings name in a workbook. A binding that cannot be read changes nothing.

Arguments: `handle`, `workbook`

Result: `committed`, `bindings`, `report`, `receipt`

### `save`

Writes the document to its own path, or to a new path. Refuses to overwrite a file changed since it was opened, or an existing destination unless overwrite is set.

Arguments: `handle`, `path`, `overwrite`

Result: `path`, `sha256`, `previousSha256`, `size`, `writeOutcome`

### `templateDiscover`

Lists the slots, repeating rows and media slots a template offers. Writes nothing.

Arguments: `template`

Result: `slots`, `repeatingRows`, `diagnostics`, `mediaSlots`, `templateSha256`

### `templatePopulate`

Fills a template once per batch item and writes each output into a folder. All or nothing: if any item is invalid the whole batch is refused and nothing is written.

Arguments: `template`, `batch`, `token`, `outputFolder`, `overwrite`

Result: `committed`, `items`, `diagnostics`

### `templatePreview`

Validates every item of a template batch and returns a token binding the review to the exact template and batch. Writes nothing.

Arguments: `template`, `batch`

Result: `isValid`, `items`, `diagnostics`, `token`, `limits`

### `toBytes`

Returns the document's current bytes as base64.

Arguments: `handle`

Result: `contentBase64`, `sha256`, `size`
