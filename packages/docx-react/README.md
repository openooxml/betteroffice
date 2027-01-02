# @betteroffice/docx-react

React DOCX editor and viewer with a toolbar, paginated canvas, comments, and tracked changes.
The engine runs in a Web Worker by default; document reads, edits, and exports return promises.

## Install

```bash
bun add @betteroffice/docx-react react react-dom
```

Browsers: Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.

Peer dependencies: `react` and `react-dom` 18 or 19.

## Usage

```tsx
import { useState } from 'react';
import { DocxEditor } from '@betteroffice/docx-react';
import '@betteroffice/docx-react/styles.css';

export function Editor({ onSave }: { onSave: (bytes: ArrayBuffer) => void }) {
  const [file, setFile] = useState<File | null>(null);
  return (
    <>
      <input type="file" accept=".docx" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
      <div style={{ height: 600 }}>
        <DocxEditor
          file={file}
          fileName={file?.name ?? 'report.docx'}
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

Import the stylesheet once at the application entry, page, or layout level. Use a browser-only
component when integrating with server rendering. See [hosting](https://docs.betteroffice.dev/docs/migrating-to-0-5#hosting) for worker, chunk and CSP needs.

## Key options

All props below are optional. Omit the document source to show the placeholder.

| prop | type | description |
| --- | --- | --- |
| `file` | `ArrayBuffer \| Uint8Array \| Blob \| File \| null` | DOCX file to open. Passing `null` works like omitting `file`. |
| `fileName` | `string` | Document name in the title bar. |
| `documentBuffer` | `ArrayBuffer \| Uint8Array \| Blob \| File \| null` | Deprecated. Takes precedence over `file` when both are set. |
| `documentName` | `string` | Deprecated. Takes precedence over `fileName` when both are set. |
| `fonts` | `DocxAsyncEditorProps['fonts']` | Supply font faces as `{ family, data }` or `{ family, src }`. |
| `document` | `Document \| null` | Parsed model from `@betteroffice/docx`, as an alternative source. |
| `mode` | `'editing' \| 'suggesting' \| 'viewing'` | Direct edits, tracked changes, or viewing; defaults to `'editing'`. |
| `readOnly` | `boolean` | Disable editing and hide the default toolbar and rulers. |
| `author` | `string` | Author for comments and tracked changes. |
| `onSave` | `DocxAsyncEditorProps['onSave']` | Called as `onSave(buffer: ArrayBuffer, info?)` with DOCX bytes and optional save information. |
| `onSaveRequest` | `() => boolean \| void \| Promise<boolean \| void>` | Own the UI save workflow before serialization. |
| `downloadOnSave` | `boolean` | Download a copy on UI saves. Defaults to `true` even with `onSave`. |
| `onDocumentChange` | `(change: DocxDocumentChange) => void` | Receive `{ version }` after a committed edit. |
| `autosave` | `boolean \| AutosavePolicy` | Save after a quiet period; omitted is off, `false` pauses. Never downloads and stores no preference. |
| `onSaveState` | `(state: AutosaveState, info: AutosaveInfo) => void` | Receive `idle`, `dirty`, `saving`, `saved` and `error` for host chrome. |
| `onError` | `(error: Error, info?: DocxErrorInfo) => void` | `info.recoverable` is `true` when the editor can keep working. |
| `collaboration` | `DocxEditorCollaborationOptions` | Configure the shared replica. |
| `showToolbar` | `boolean` | Show built-in or supplied chrome; defaults to `true`. |
| `toolbar` | `ReactNode` | Replace the toolbar; `null` hides it. The composition API can change in minor releases. |
| `showRuler` | `boolean` | Show the ruler; defaults to `false`. |
| `showZoomControl` | `boolean` | Show zoom controls; defaults to `true`. |
| `showHiddenText` | `boolean` | Include hidden text in layout; defaults to `false`. |
| `trackedChanges.appearance` | `'default' \| 'word'` | Set to `'word'` for Word’s All Markup view with author colors, underlined insertions, struck deletions, and margin change bars. Defaults to `'default'`. |
| `previewFirstPage` | `boolean` | Paint a display-only first page while the document opens; off by default and ignored with collaboration. |
| `localizedNormalName` | `string` | Exact name of the localized Normal style, such as `Normalny`, whose font size the built-in Normal takes over when a `file` opens; off by default. |
| `onFirstPagePainted` | `() => void` | Called once per document when its first pages paint. |
| `onReady` | `(api: DocxEditorRef) => void \| (() => void)` | Worker editor: called once per document after its first page has painted, on a later turn, with the api the ref exposes, and never after the editor has unmounted or the file has changed. |
| `pageMirror` | `'full' \| 'text'` | Accessible page DOM; defaults to `'full'`. |
| `measurementFontProvider` | `BundledFontProvider` | Override the measurement font provider for this editor. |
| `i18n` | `Translations` | Locale overrides from `@betteroffice/docx-i18n`. |
| `plugins` | `readonly DocxPlugin[]` | Host extensions with managed lifecycle and permissions. |
| `memoryBudget` | `DocxMemoryBudget` | Memory pressure thresholds and an optional worker allocation limit. |
| `onMemoryPressure` | `(pressure: DocxMemoryPressure) => void` | Receive memory pressure level changes. |

Use `file` and `fileName` in place of `documentBuffer` and `documentName`.
The default editor uses the async API. Set `legacySyncApi` to enable the synchronous API.
The deprecated props `documentBuffer`, `documentName`, and `legacySyncApi` work through 0.x
and are planned for removal in 1.0.0.

`onChange` receives a full `Document` and works only with `legacySyncApi`. The default worker editor
refuses it, shows an error in place of the document, and reports the error through `onError`. Use
`onDocumentChange` for version notifications. `experimentalWorkerOpen={false}` is deprecated; the
worker editor is the default.

## Editor ref

`DocxEditorRef` exposes async document operations and the editor's command store, `commands`.
Await `save()` to export DOCX bytes, or `flushPendingInput()` before a separate host operation
that must include accepted typing and the current selection. Flushing waits for active IME
composition and rejects if input fails, the document is replaced, or the editor unmounts.
Queued work that cannot run is refused with the exported `DocxCommandAdmissionError`, whose
`code` names the cause.

Use `readPositionAtPoint(clientX, clientY)` for a versioned text target at viewport coordinates.
Use `scrollToParagraph(paraId)` for async paragraph navigation. Both support the default worker
runtime. There, a paragraph inside a header, footer, footnote or endnote returns `false`.
Use `refreshPageNumbers()` to update the page numbers in the table of contents as one undoable
edit. It returns the number of changed page numbers, and `skipped` lists the lines with a page
number that was not updated.

`getPositionAtPoint` and `scrollToParaId` throw `DocxSyncApiError` on the default editor; use
`readPositionAtPoint` and `scrollToParagraph`.

## Host saves

`onSaveRequest` handles File > Save and Cmd/Ctrl+S before serialization. Return `true` to continue
the built-in save; return `false` or nothing to suppress it. Async callbacks are awaited, overlapping
UI requests share one workflow, and errors reach `onError`.

Calling `save()` inside that callback exports directly without invoking `onSaveRequest` again.
`onSave` receives the exported buffer; `downloadOnSave={false}` disables the additional UI download.

## Autosave

`autosave` runs the same export after the host's quiet period: `idleMs` after the last change and at
the latest `maxMs` after the first unsaved one (`autosave={true}` takes 2000 and 60000). It calls the
ref's `save()`, so `onSave` receives the bytes and nothing downloads, and it does not run
`onSaveRequest`; `autosave={false}` pauses and keeps changes pending. `onSaveState` reports `idle`, `dirty`,
`saving`, `saved` and `error`, with `{ at, bytes?, version?, error?, failures? }`; render the chip
yourself, keep the preference yourself. One save runs at a time, a failure retries with backoff up to
`maxRetries`, and unmounting drops unsaved changes, so call `save()` first to keep them.

Autosave runs on the default worker editor only, stays off during collaboration and while read-only, and needs `onSave`.

`saved` means the bytes reached `onSave` (the upload is the host's), and a manual `save()` does not clear `dirty`. Edits made while `autosave` was absent are not picked up when it is turned on.

## Loading and accessibility

`previewFirstPage` paints a display-only preview while the document opens. Editing and plugin
activation wait for the full document. `onFirstPagePainted` lets a host dismiss its loading UI
when either preview or full-document pages first appear.

`pageMirror="text"` keeps readable text, links, and tables with less DOM work. It omits on-page
text positions for assistive technology and elements for plugin DOM range queries.

In the default editor, Tab and Shift+Tab stay in the document while editing. Press Escape first to
move focus out of it with them.

`getTotalPages()` returns the current, possibly provisional, page count. Await
`whenLayoutComplete()` for the final count; pages outside the viewport are built when shown.

## Host search

`search(query, options?)` on the ref highlights body matches, including tables, without moving
selection or focus. It returns a promise and works in viewing mode; matching is case-insensitive
unless `caseSensitive` is set. An empty query clears the search.

`searchNext()` and `searchPrevious()` wrap through matches; `searchGoTo(index)` selects a match.
Read state with `getSearchState()`, subscribe with `onSearchChange()`, and clear with `clearSearch()`.

## Host proposals

The ref's `proposeChanges()`, `setProposalStates()`, `withdrawProposals()`, and `getProposals()`
manage tracked changes grouped by host proposal IDs. Decisions preview accepted proposals as plain
text and hide rejected ones; withdrawal settles those decisions outside undo history.

Set `allowHostProposals` to permit proposals in read-only or viewing mode. Set
`showHostProposalsInSidebar` as well to display proposal cards. Both are off by default;
proposal access does not enable typing, edit batches, commands, or plugin writes.

## Toolbar and plugins

Use the composition API to arrange built-in controls or supply external chrome;
see [compose the DOCX toolbar](https://docs.betteroffice.dev/docs/javascript#compose-the-docx-toolbar).
Both the composition and plugin APIs can change in minor releases. For host panels, overlays,
sidebar items, lifecycle, and granted operations, see
[host DOCX editor plugins](https://docs.betteroffice.dev/docs/javascript#host-docx-editor-plugins).

Plugins read `snapshot.focused` and `snapshot.locale`, and receive
`focus-change` and `locale-change`. Focus covers the document surface; docked panels
and toolbar controls are outside. Locale is the canonical `i18n._lang`, defaulting to `en`.
`geometry.viewport` is the visible document area in overlay-layer pixels;
`viewport-change` reports scroll, resize, or zoom changes, with `null` when no layout is shown.

`selection-settle` reports the current selection after a minimum quiet window of
350 ms; engines may wait longer for input or layout. Sources are `pointer`, `touch`
and `keyboard`; programmatic changes use `keyboard`. `snapshot.selectionSettled`
is false while the selection changes. These experimental signals are on for installed
plugins. `geometry.getAnchorGeometry({ kind: "selection" })` anchors to the live
selection. Superseded retained contexts or unavailable layouts return `layout-unavailable`
before the no-selection check, which returns `missing-target`. Mapping and display-range
reads may be `pending`; `readAnchorGeometries` waits up to two seconds for selection
targets, then answers `layout-unavailable`. A mixed call resolves when its slowest target
does. Collapsed selections return a caret anchor and empty `rects`. In the read-only
viewer, header and footer selections return `unsupported`; body selections still return geometry.

## Edit batches and paragraph anchors

The ref's `readParagraphs`, `findText`, `validateEdits`, and `applyEdits` flush pending input before
version-checked operations. See [DOCX edit batches](https://docs.betteroffice.dev/docs/javascript#edit-docx-in-version-checked-batches)
and [paragraph anchors](https://docs.betteroffice.dev/docs/javascript#docx-paragraph-anchors)
for target addressing, persisted identities, and refusals.

Granted mutating built-in commands require `document: "write"`. A trusted `click`, `keydown`,
or `pointerup` in the plugin's own UI, including its contributed toolbar buttons, admits
that plugin's mutating calls until the event finishes dispatching, including the handler
and microtasks queued before it settles, whichever of the plugin's code paths makes them.
Another plugin's calls and calls after the window closes refuse with `unsupported-policy`.

## Structured export and content controls

For `exportStructuredWithPages(options)` in the default worker editor, see
[page fragments](https://docs.betteroffice.dev/docs/javascript#page-fragments) for revision views,
layout requirements, and geometry.

The ref's `listContentControls` and `findContentControls` inspect controls before version-checked
fills; see [content controls](https://docs.betteroffice.dev/docs/javascript#fill-docx-content-controls).

## Collaboration

The `collaboration` prop connects the worker editor to a shared replica. See the
[collaboration guide](https://docs.betteroffice.dev/docs/collaboration) for replica callbacks,
shared initial state, transport wiring, and checkpoints.

## Fonts and localization

Configure optional measurement fonts before mounting editors; see
[font setup](https://docs.betteroffice.dev/docs/packages#fonts). Use `measurementFontProvider` for
an editor-specific provider. Embedded font faces are isolated between documents and released when
the editor unmounts or loads another document.

Pass locale strings through `i18n`; strings and translation types are published in
[`@betteroffice/docx-i18n`](https://www.npmjs.com/package/@betteroffice/docx-i18n).

## Memory and recovery

`getMemoryStats()` reports main-thread and worker WebAssembly memory. `onMemoryPressure` reports
threshold crossings; `memoryBudget` defaults to warning at 75% and critical at 90% of 4 GiB.
`memoryBudget.workerLimitBytes` caps worker editing-core allocations.

A failed worker is replaced, reopening the source and replaying edits: again once the new worker has
made a checkpoint, and at most three times in ten minutes. For byte sources, recovery uses the last
checkpoint, so undo history reaches back to that checkpoint. An edit that cannot be replayed is left
out with the edits behind it and those made while the worker restarts, and the editor shows the text
typed in them so that it can be copied.
If recovery fails, `onError` reports the failure and editing stops. Collaboration sessions report
worker failure without automatic replacement.

## Documentation

- [JavaScript guide](https://docs.betteroffice.dev/docs/javascript)
- [Collaboration guide](https://docs.betteroffice.dev/docs/collaboration)
- [Package guide](https://docs.betteroffice.dev/docs/packages)
- [Core package on npm](https://www.npmjs.com/package/@betteroffice/docx)
- [Locale strings on npm](https://www.npmjs.com/package/@betteroffice/docx-i18n)
- [Repository](https://github.com/openooxml/betteroffice)
