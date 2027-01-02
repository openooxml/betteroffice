# @betteroffice/xlsx

Framework-free XLSX parsing, formula calculation, editing, and rendering through a Rust/WebAssembly
engine. Includes canvas painting, viewport, hit-testing, accessibility, and clipboard helpers.

## Install

```bash
bun add @betteroffice/xlsx
```

Browsers: Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.

No peer dependencies.

## Usage

Sheet, row and column indices are zero-based, so `editCell(0, 9, 2, ...)` writes cell C10 on the
first sheet.

```ts
import { initWasm, openWorkbook } from '@betteroffice/xlsx';

export async function updateWorkbook(bytes: Uint8Array): Promise<Uint8Array> {
  await initWasm();
  const workbook = openWorkbook(bytes);
  try {
    workbook.editCell(0, 9, 2, '=SUM(C1:C9)');
    return workbook.save();
  } finally {
    workbook.dispose();
  }
}
```

Cell input parses text, numbers, booleans, and formulas;
formulas start with `=`. Editing a cell recalculates its dependents.

On a protected sheet, `editCell`, `editCells`, `patchRangeStyle`, `setNumberFormat`,
`applyFormat`, `moveChart` and `resizeChart` throw for locked cells, formats and chart moves and resizes the protection
forbids, as Excel does. Pass `{ protectedSheets: 'allow' }` as their last argument to write
through the protection, which stays in the file; a collaborative workbook refuses it.
`addPicture` inserts PNG or JPEG bytes. Use its `pictureId` or an ID from `pictures(sheet)` with `movePicture`, `resizePicture` or `removePicture`. The same protection rules apply.

## Entry points

These entry points are exported from `@betteroffice/xlsx`:

| entry point | description |
| --- | --- |
| `initWasm(input?)` | Initialize the engine; concurrent calls share initialization. |
| `decodeFontFace(bytes, { codec, dict?, maxOutput? })` | Asynchronously decode a packed font with the selected engine into `{ font, payload? }` ArrayBuffers; rejects on invalid options or decode errors without retrying another decoder. |
| `openWorkbook(bytes, options?)` | Open XLSX bytes as a synchronous `WorkbookHandle` after initialization. |
| `openWorkbookSession(bytes, options?)` | Open a workbook in a dedicated worker with asynchronous access. |
| `paintDisplayList(ctx, frame, dpr, origin?)` | Paint a display list onto a canvas 2D context. |
| `isPngExportAvailable()` | Check whether the initialized engine supports PNG export. |
| `isProposalsAvailable()` | Check whether the initialized engine supports edit proposals. |
| `exportXlsxStructured(bytes, options?)` | Asynchronously export stored workbook content from bytes. |
| `exportXlsxMarkdown(bytes, options?, markdownOptions?)` | Asynchronously export Markdown from bytes. |

`initWasm()` loads the packaged WASM asset by default. Pass WASM bytes or a compiled
`WebAssembly.Module` in runtimes that cannot fetch that URL. Dispose workbook handles when finished.

## Canvas rendering and grid helpers

`WorkbookHandle.displayList(viewport)` returns the active sheet's display list. Size the backing store
for the device pixel ratio and give the canvas its logical CSS dimensions:

```ts
import { paintDisplayList, type WorkbookHandle } from '@betteroffice/xlsx';

export function drawWorkbook(workbook: WorkbookHandle, canvas: HTMLCanvasElement) {
  const dpr = window.devicePixelRatio || 1;
  canvas.width = 800 * dpr;
  canvas.height = 600 * dpr;
  canvas.style.width = '800px';
  canvas.style.height = '600px';
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Canvas 2D is unavailable');
  const frame = workbook.displayList({ x: 0, y: 0, width: 800, height: 600 });
  paintDisplayList(ctx, frame, dpr);
}
```

For a custom grid, use `cellAtPoint`, `cellRect`, and `rangeRect` for hit-testing and geometry,
`buildA11yGrid` for accessibility data, and `toTsv` / `fromTsv` for clipboard text.
The `@betteroffice/xlsx/headless` entry exports pure grid helpers and types without the canvas painter
or WASM loader.

## Range moves

`workbook.moveRange(sheet, source, destination)` moves an A1 range within a sheet and rewrites
references in one undo step; the destination is the new top-left cell. Surface errors when a move is
refused rather than discarding the source workbook.

## Filling a range

`workbook.fillRange(sheet, source, destination)` copies the A1 source block over the complete
destination rectangle as one undo step. `destination` includes the source and must start at its
top-left corner; cells outside the source are filled by tiling the source block. Values, cached
formula results, and styles are copied, and formulas are translated by their relative offset with
`$` references kept. This is copy tiling only — there is no series or trend detection. Array
formulas, merged cells, Excel tables, charts anchored in either rectangle, hyperlinks, conditional
formats covering only part of the filled cells, and sheets whose file keeps comments, data
validations or extension rules are refused before the workbook changes, so surface the error and
keep the selection where it was.

## Printing and PNG export

`workbook.printDisplayList(sheet, range, metrics, gridlines)` renders an A1 range using `PrintMetrics`
measured from the workbook's normal font. The caller chooses paper size, margins, and pagination;
`paintDisplayList` accepts an optional origin in backing-store pixels for positioning the result.

`await workbook.renderPng({ sheet, viewport })` draws a viewport of a sheet, and
`await workbook.renderPng({ sheet, range })` a cell range, as PNG bytes. `sheet` is a zero-based index or
a tab name; `range` is an A1 string, `{ kind: 'a1', a1 }`, zero-based `{ kind: 'rowCol', start, end }`, or `'used'`
for the sheet's used range at call time.
Options are `{ scale, maxWidth, maxHeight, signal, fonts, onDiagnostic }`. `onDiagnostic` is told once per export, as
`{ code: 'picture-unavailable', pictures }`, which pictures could not be drawn. The editor's painter draws on a canvas. Without
`fonts`, it loads the bundled faces `@betteroffice/xlsx-native` draws the sheet's fonts with, so both engines
match, and rejects if one fails to load. A `fonts` list, even an empty one, replaces the bundled faces: a family it
does not cover is painted with the engine's built-in substitute, whose pixels differ between the canvas and native
engines. A supplied face that fails to load rejects with `PngExportError` code `font-unavailable`. Without a canvas, it rejects with
code `canvas-unavailable`; use `@betteroffice/xlsx-native` for PNG export in that environment.
`isPngExportAvailable()` reports whether PNG export can run.

## Worker sessions

Node.js >= 20.16 / 22.3 runs worker sessions on `worker_threads`, keeping the process alive until the session is disposed.

The low-level `openWorkbookSession` API (also exported from `@betteroffice/xlsx/worker`) can
change in minor releases. It returns a `WorkbookSession` with
promise-returning operations through `session.call`, plus asynchronous `session.save()` and
`session.dispose()` methods.

The React editor uses a worker by default and exposes its own asynchronous API. Use
[`@betteroffice/xlsx-react`](https://www.npmjs.com/package/@betteroffice/xlsx-react) for the editor UI.

## Edit proposals

`workbook.propose(agentId, note, edits)` stages cell edits for review without applying them.
`listProposals`, `acceptProposal`, and `rejectProposal` manage that queue; acceptance applies the
proposal as one undo step and recalculates dependents. Check `isProposalsAvailable()` first;
acceptance throws `StaleProposalError` if targeted cells have changed since staging. Listed proposals
name those cells in `staleTargets`, so a host can warn before accepting.

## Version-checked edit batches

`readCells` returns cells with their version; `validateEdits` checks a batch without committing it,
and `applyEdits` applies all steps or returns a typed refusal without changing the workbook.
See [Edit XLSX in version-checked batches](https://docs.betteroffice.dev/docs/javascript#edit-xlsx-in-version-checked-batches)
for targets, guards, supported steps, and limits.

## Structured export

`exportStructured` and `exportMarkdown` read committed content with positional anchors and diagnostics
without recalculating formulas. See
[Export XLSX content with anchors](https://docs.betteroffice.dev/docs/javascript#export-xlsx-content-with-anchors)
for scopes, hidden content, limits, and byte-based exports.

## Collaboration

The `@betteroffice/xlsx/collaboration` entry exports `CollaborationProvider` for connecting replicas
to a binary transport. See the [collaboration guide](https://docs.betteroffice.dev/docs/collaboration)
for provider lifecycle, transport setup, and shared starting state.

Open the workbook with `openWorkbook(bytes, { collaborative: true })`. Collaborative workbooks
synchronize cell content, formulas, styles, column widths and row heights, row and column
visibility, freeze panes, merged cells, single hyperlinks, chart positions, defined names,
conditional formats, auto filters and sheets added at the end, with local undo and redo whose
effects synchronize.

Other structural edits are refused without changing the workbook: `applyOps` throws and editor
sessions report the command as refused with reason `unsupported`. That covers inserting or deleting
rows and columns, adding a sheet anywhere but the end, removing, moving or renaming sheets and chart
edits beyond moving a chart. See the
[collaboration guide](https://docs.betteroffice.dev/docs/collaboration#xlsx-limits) for the reasons.

## Operation profiles

`editCellProfiled`, `applyOpsProfiled`, and `displayListProfiled` return engine stage durations in
milliseconds alongside their results. See
[Operation profiles](https://docs.betteroffice.dev/docs/javascript#operation-profiles).

## Documentation

- [JavaScript guide](https://docs.betteroffice.dev/docs/javascript)
- [Package guide](https://docs.betteroffice.dev/docs/packages)
- [React editor on npm](https://www.npmjs.com/package/@betteroffice/xlsx-react)
- [Repository](https://github.com/openooxml/betteroffice)
