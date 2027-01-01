# @betteroffice/xlsx-react

React XLSX editor with a canvas grid, toolbar, selection, keyboard input, and clipboard support.
The engine runs in a Web Worker by default, with promise-returning host operations and exports.

## Install

```bash
bun add @betteroffice/xlsx-react react react-dom
```

Browsers: Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.

`react` and `react-dom` 18 or 19 are peer dependencies; the XLSX core is included as a dependency.

## Usage

```tsx
import { useState } from 'react';
import { XlsxEditor } from '@betteroffice/xlsx-react';

export function Editor({ onSave }: { onSave: (bytes: Uint8Array) => void }) {
  const [file, setFile] = useState<File | null>(null);
  return (
    <>
      <input type="file" accept=".xlsx" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
      <div style={{ height: 600 }}>
        <XlsxEditor
          file={file}
          fileName={file?.name ?? 'report.xlsx'}
          onSave={onSave}
          onError={(error, info) => {
            if (info?.recoverable) console.warn(error);
            else console.error(error);
          }}
        />
      </div>
    </>
  );
}
```

Give the editor's container a height. No stylesheet is required.
See [hosting](https://docs.betteroffice.dev/docs/migrating-to-0-5#hosting) for worker, chunk and CSP needs.

## Key options

The default props are described by `XlsxAsyncEditorProps`:

| prop | type | description |
| --- | --- | --- |
| `file` | `ArrayBuffer \| Uint8Array \| Blob \| File \| null` | XLSX file to open. Pass `null` or omit `file` to show the file prompt. |
| `fileName` | `string` | Download name; defaults to `workbook.xlsx`. |
| `fonts` | `readonly FontDefinition[]` | Supply font faces as `{ family, data }` or `{ family, src }`. |
| `onReady` | `(api: XlsxAsyncEditorApi) => void \| (() => void)` | Receive the editor API; optionally return cleanup. |
| `onSave` | `(bytes: Uint8Array) => void` | Receive saved workbook bytes. |
| `onSaveRequest` | `() => boolean \| void \| Promise<boolean \| void>` | Intercept saves; return `true` to continue. |
| `downloadOnSave` | `boolean` | Download a copy on UI saves. Defaults to `true` only without `onSave`. |
| `onDocumentChange` | `(change: XlsxDocumentChange) => void` | Receives `{ version }` after a committed edit. |
| `autosave` | `boolean \| AutosavePolicy` | Save after a quiet period; omitted is off, `false` pauses. Never downloads and stores no preference. |
| `onSaveState` | `(state: AutosaveState, info: AutosaveInfo) => void` | Receive `idle`, `dirty`, `saving`, `saved` and `error` for host chrome. |
| `initialZoom` | `number` | Initial scale, clamped to 0.1 through 5; defaults to 1. |
| `loadingIndicator` | `React.ReactNode` | Shown while a supplied file opens. Until the editor's code has loaded it is shown in normal flow, as before. Once the editor has mounted it is shown over the grid area, in an overlay whose size does not affect the editor's layout; there it is not interactive by default: pointer input passes through it to the grid, and a control inside it that re-enables pointer input takes that input instead of the grid. |
| `style` | `React.CSSProperties` | Overrides root inline styles. |
| `onChange` | `() => void` | Called after a user edit changes the workbook. |
| `onError` | `(error: Error, info?: { recoverable: boolean }) => void` | `info.recoverable` is `true` when the editor can keep working. |
| `readOnly` | `boolean` | Block user edits while keeping navigation and selection. |
| `toolbar` | `React.ReactNode` | Replace the default toolbar; `null` removes it. |
| `showToolbar` | `boolean` | `false` hides the toolbar region, including custom content. |
| `collaboration` | `XlsxEditorCollaborationOptions` | Configure the editor-owned replica; `presence` shows who else is in the workbook. |
| `i18n` | `Translations` | Override UI strings using `@betteroffice/xlsx-i18n`. |
| `plugins` | `readonly XlsxPlugin[]` | Install host plugins. |
| `pluginGrants` | `Readonly<Record<string, XlsxPluginGrant>>` | Grant capabilities by plugin ID. |
| `onPluginError` | `(error: XlsxPluginError) => void` | Receive plugin failures. |
| `className` | `string` | CSS class for the editor root. |

All listed props are optional. The default toolbar is hidden when `readOnly`; a supplied `toolbar`
remains visible unless `showToolbar` is `false`.

Omit `legacySyncApi` to use the default asynchronous editor API. This deprecated prop
enables the synchronous API on the in-thread engine. It stays available through 0.x
and is planned for removal in 1.0.0.

## Editor API

`onReady` receives `XlsxAsyncEditorApi`. Its exports wait for pending editor input before reading the
workbook, and its command store is shared with the toolbar and host controls.

| member | purpose |
| --- | --- |
| `hydrated` | Whether the worker editor is ready. |
| `whenHydrated()` | Await editor readiness. |
| `failure` | Current engine failure, or `null`. |
| `commands` | Inspect command availability and execute actions asynchronously. |
| `version()`, `readCells`, `findText` | Read after pending input commits. |
| `mediaBytes(path)` | Read the original bytes of a picture part after pending input commits; `undefined` when no picture draws that path. |
| `calculationStatus()`, `setCalculationContext(ctx)` | Read live status or pin the clock and random seed for later edits after pending input commits. Pass `null` to return to the automatic clock and seed. |
| `recalculate()` | Recalculate all formulas after pending input commits and return the calculation status. |
| `readProposals()` | Read pending proposals in the order they were made, after pending input commits, each marked `stale` when it no longer applies cleanly to the current workbook. |
| `readConditionalFormats({ sheetId })` | Read a sheet's rules and workbook version after pending input commits. An unknown sheet returns `ok: false` and an empty `rules` array. |
| `readDataValidations({ sheetId, range? })` | Read a sheet's data validation rules, or only those on an A1 `range`, after pending input commits. An unknown sheet returns `ok: false` and an empty `rules` array. |
| `readSheetLayout({ sheetId, columns?, rows? })` | Read column widths and row heights with the workbook version after pending input commits. `columns` and `rows` are inclusive A1 spans (`"B:D"`, `"C"`, `"2:5"`, `"7"`); an omitted span returns an empty array. Each zero-based index gets `width`, the stored column width in characters, or `height`, the declared row height in points before rows autofit their content, with the sheet default when unsized, and `hidden`; a hidden track reports what unhiding it restores. An unknown sheet, an unparsable span or more than 100,000 entries in total returns `ok: false` with empty arrays. |
| `readDefinedNames(request?)` | Read a page of defined names after pending input commits. Omit `scope` for all names, pass `null` for workbook names, or pass a zero-based sheet index for local names. |
| `validateEdits`, `applyEdits` | Validate or apply version-checked batches; refuse while read-only. |
| `save()` | Commit input, return bytes and call `onSave` without downloading or consulting `onSaveRequest`. |
| `save({ warnings: true })` | Save the same way and return `{ bytes, warnings }`. |
| `focus()` | Focus the editor. |
| `renderPng`, `printDisplayList` | Render asynchronously. `renderPng` takes `{ sheet, viewport }` or `{ sheet, range }`. |
| `exportStructured`, `exportMarkdown` | Export content asynchronously. |
| `proposeChanges({ agentId, note, edits })` | Add cell edits for people to accept or reject. |
| `collaboration` | Asynchronous collaboration replica, or `null`. |
| `recoverySave()` | Recover bytes after a non-collaborative worker session fails. |

Treat the API as belonging to the open document. Return cleanup from `onReady` to release host
subscriptions when that document is replaced or the editor unmounts.

## Saving

Use `await api.commands.execute('save', null)` to save from host UI. The command waits for accepted
input and calls `onSave` when supplied. It also downloads when `downloadOnSave ?? !onSave` is true.
Use `await api.save()` to receive bytes directly without downloading or consulting `onSaveRequest`.

`onSaveRequest` intercepts toolbar saves, the save command, and Ctrl/Cmd+S before serialization.
Return `true` to continue built-in saving; `false` or `void` handles or cancels the request. Promises
are awaited, concurrent requests are coalesced, and requests for replaced documents are discarded.

### Autosave

`autosave` saves through `api.save()` after the host's quiet period: `idleMs` after the last change
and at the latest `maxMs` after the first unsaved one (`autosave={true}` takes 2000 and 60000).
`onSave` receives the bytes and nothing downloads, and autosave does not run `onSaveRequest`;
`autosave={false}` pauses and keeps changes pending. `onSaveState` reports `idle`, `dirty`, `saving`, `saved`
and `error` with `{ at, bytes?, version?, error?, failures? }`; render the status yourself, keep the
preference yourself. One save runs at a time, a failure retries with backoff up to `maxRetries`, and
unmounting drops unsaved changes, so call `save()` first to keep them.

Autosave runs on the default worker editor only, stays off during collaboration and while read-only, and needs `onSave`.

Commands return a success or a typed failure. A refused cell draft must be corrected or discarded
before saving can complete. `recoverySave()` requires a failed non-collaborative worker session and
returns `{ bytes, recovery: true }`.

`saved` means the bytes reached `onSave` (the upload is the host's), and a manual `save()` does not clear `dirty`.

## Toolbar

The toolbar composition API can change in minor releases. Use `toolbar` to supply controls
connected to the editor's command store. See
[Compose the XLSX toolbar](https://docs.betteroffice.dev/docs/javascript#compose-the-xlsx-toolbar)
for built-in parts, custom controls, and command results.

## Plugins and edit batches

The plugin API can change in minor releases. Plugins contribute panels,
overlays, and commands through restricted clients; their read and edit
clients support version-checked operations. See
[Host XLSX editor plugins](https://docs.betteroffice.dev/docs/javascript#host-xlsx-editor-plugins)
and [Edit XLSX in version-checked batches](https://docs.betteroffice.dev/docs/javascript#edit-xlsx-in-version-checked-batches).

Plugins read `snapshot.focused` and `snapshot.locale`, and receive
`focus-change` and `locale-change`. Focus covers the document surface; docked panels
and toolbar controls are outside. Locale is the canonical `i18n._lang`, defaulting to `en`.
`layout.viewport` remains the grid viewport in sheet pixels.

`proposal-change` carries `generation`, `version` and `previewVersion` when host
proposals or their stale-decision state change, including committed edits while
proposals remain. `geometry.getAnchorGeometry({ kind: 'proposal', id })` returns
visible cell `rects`, their bounding `anchor` and the grid's `pageRect` in overlay
pixels, alongside `version`, `previewVersion` and `layoutId`. XLSX does not expose
`layout.previewVersion`; use the event's or anchor result's value for proposal state.
Failures carry `{ code, message }`: `unknown-proposal` for an unregistered id,
`missing-target` for no visible cells, `pending` while proposals refresh,
`read-failed` when they cannot be read, and `layout-unavailable` for a superseded
context or unpainted layout. The result type also allows `stale-version`,
`ambiguous-target` and `unsupported`.

`selection-settle` reports the current selection after a minimum quiet window of
350 ms; engines may wait up to 1.5 seconds longer for paint. Sources are `pointer`,
`touch` and `keyboard`; programmatic changes use `keyboard`. `snapshot.selectionSettled`
is false while the selection changes. These experimental signals are on for installed
plugins. `geometry.getAnchorGeometry({ kind: "selection" })` anchors to the live
selection. Superseded retained contexts or unpainted layouts return `layout-unavailable`
before the missing-selection check. Charts and absent selections return `missing-target`;
cells on another sheet or offscreen return `layout-unavailable`. `readAnchorGeometries`
returns the same answers in a promise. In-cell editing anchors to the cell.

Granted mutating built-in commands require `document: "write"`. A trusted `click`, `keydown`,
or `pointerup` in the plugin's own UI, including its contributed toolbar buttons, admits
that plugin's mutating calls until the event finishes dispatching, including the handler
and microtasks queued before it settles, whichever of the plugin's code paths makes them.
Another plugin's calls and calls after the window closes refuse with `unsupported-policy`.

## Structured export

Await `api.exportStructured()` or `api.exportMarkdown()` for content with positional anchors and
omission diagnostics. See
[Export XLSX content with anchors](https://docs.betteroffice.dev/docs/javascript#export-xlsx-content-with-anchors)
for scopes, hidden content, and export limits.

## Collaboration

Pass `collaboration` and connect a provider when `collaboration.onReplica` publishes the replica.
The editor retains its default worker runtime; see the
[collaboration guide](https://docs.betteroffice.dev/docs/collaboration) for transport setup and cleanup.

## Documentation

- [JavaScript guide](https://docs.betteroffice.dev/docs/javascript)
- [Collaboration guide](https://docs.betteroffice.dev/docs/collaboration)
- [Package guide](https://docs.betteroffice.dev/docs/packages)
- [XLSX core on npm](https://www.npmjs.com/package/@betteroffice/xlsx)
- [Localization package on npm](https://www.npmjs.com/package/@betteroffice/xlsx-i18n)
- [Repository](https://github.com/openooxml/betteroffice)
