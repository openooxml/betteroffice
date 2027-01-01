# @betteroffice/docx

Framework-free DOCX parsing, serialization, CRDT editing, layout, and canvas rendering backed by
Rust/WebAssembly. Use it for document processing or a custom editor adapter.

## Install

```bash
bun add @betteroffice/docx
```

Browsers: Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.

No peer dependencies. `@betteroffice/fonts` is installed with it as a dependency; the CJK and international font packs are optional.

## Usage

An unchanged model saves byte for byte when the writer leaves the core properties unchanged.
To save without stamping, set `updateModifiedDate: false` and leave `modifiedBy` unset.
To keep unchanged content while editing, use `createYrsSession`, `seedFromDocx` and `saveYrsDocx`.

```ts
import { readFile, writeFile } from 'node:fs/promises';
import { parseDocx, repackDocx } from '@betteroffice/docx';

const document = await parseDocx(await readFile('input.docx'));
// document.package.document.content: the body's paragraphs and tables
// document.package also holds styles, numbering, theme, media, headers and footers
const bytes = await repackDocx(document, { updateModifiedDate: false });
await writeFile('output.docx', new Uint8Array(bytes));
```

## Entry points

| entry point | description |
| --- | --- |
| `parseDocx` | Read an `ArrayBuffer`, `Uint8Array`, `Blob`, or `File` into a document model. |
| `repackDocx`, `repackDocxWithWarnings` | Save a parsed model against its original package; the latter also returns save warnings. |
| `createDocx` | Write a new document model without an original package. |
| `decodeFontFace(bytes, { codec, dict?, maxOutput? })` | Asynchronously decode a packed font with the engine into `{ font, payload? }` ArrayBuffers; rejects on invalid options or decode errors without retrying another decoder. |
| `createYrsSession` (from `@betteroffice/docx/yrs`) | Asynchronously create a CRDT editing session. |
| `saveYrsDocx` (from `@betteroffice/docx/yrs`) | Save a session opened from DOCX bytes, returning bytes and persisted paragraph anchors. |

For a React editor and viewer, use
[`@betteroffice/docx-react`](https://www.npmjs.com/package/@betteroffice/docx-react).

## Runtime and assets

The package ships container, parser, layout, and editing WebAssembly assets in `dist/generated/`.
Async entry points load the assets they need; no manual initialization is required for parsing or
creating a session. Preserve the packaged asset URLs when bundling for a browser.

Core sessions expose synchronous editing and read methods after asynchronous creation. The React
editor runs its engine in a Web Worker by default and exposes promise-returning document reads,
edits, and exports. Release a direct session with `session.destroy()` when finished.

## Worker sessions

Node.js >= 20.16 / 22.3 runs worker sessions on `worker_threads`, keeping the process alive until the session is disposed. Outside browsers the DOCX worker opens, reads and saves documents; for headless editing use the in-thread edit session (`createYrsSession` from `@betteroffice/docx/yrs`, then `session.openDocx`), which is fully supported, because the worker editor session paints frames and needs `OffscreenCanvas`.

## Page PNGs

`session.renderPng({ page }, options?)` on a `YrsSession` from `@betteroffice/docx/yrs` draws a page as PNG bytes with the editor's layout and painter. `page` is 0-based. It lays out a private replica of the session, so an open editor is undisturbed, and reuses that layout until the document changes.

```ts
const png = await session.renderPng({ page: 0 }, { scale: 2 });
```

By default the export loads the complete bundled fonts on both engines, so script text and fonts the bundled set doesn't carry take the faces the native engine draws them with. A face whose optional font pack is not installed is skipped; a Latin or international face from an installed pack that cannot load rejects with `PngExportError` (`font-unavailable`) naming it. Pass `fontProvider`, such as the provider your editor measures with, to lay out with stand-ins or your own faces instead. Without a canvas it rejects with `PngExportError` (`canvas-unavailable`); `@betteroffice/docx-native` renders the same call natively. A worker cannot decode SVG or metafile pictures, so a page with them rejects there rather than lose them.

`onDiagnostic` is also told, at most once per page and only when something was left out, `{ code: 'effects-skipped', page, effects }`: `page` is 0-based like the target, and `effects` lists kinds from `PNG_SKIPPED_EFFECT_KINDS` (`text.outline`, `text.emphasisMark`, `text.effect`, `text.modernEffects`, `text.shadow`, `text.leaderGlyphs`, `shape.effects`, `image.filter`, `image.effects`) in that order. A page reports a kind when one of its drawing primitives carries an effect of that kind that the engine does not draw on its normal path; a picture whose bytes cannot be loaded or decoded reports `picture-unavailable` and nothing else. The report describes each engine's normal path, not the pixels of the page, so a degenerate primitive carrying an effect (an empty crop, a run of spaces, a leader with no advance) still reports it. The engines draw different effects, so one page can report different kinds on the native and wasm engines.

## Undo grouping

A story is one text flow: the body, a header or footer, a footnote, or a comment.
`session.setUndoCaptureMode(mode)` selects how local transactions group into undo steps;
`session.undoCaptureMode()` reads the mode. Call `session.beginUndoCapture()` after import or seeding.

| Mode | Grouping |
| --- | --- |
| `auto` (default) | Nearby edits coalesce; switching stories closes the group. |
| `manual` | Edits coalesce until an explicit boundary, including across stories. |

`session.addUndoBoundary()` closes the current group. Changing modes also closes it while keeping
history; setting the same mode does not. In manual mode, close groups before unrelated edits.
Remote transactions stay outside local undo history; edit batches supply atomic execution.

## Selection state

`session.selectionContext(range)` aggregates formatting across a paragraph-addressed selection.
Toggle formatting is `true`, `false`, or `'mixed'`; value formatting is `null` when absent or
nonuniform. Use this state to drive custom formatting controls.

## Host proposals

`session.proposeChanges({ expectVersion, proposals })` applies a version-checked round of tracked
changes grouped by host proposal IDs, outside undo history. Each proposal names its `id`, target
`paragraph`, an `op` (`replaceText` or `insertText`) and `suggest: { author, date }` for attribution.
A refusal leaves the round unapplied.

`session.setProposalStates({ expectVersion, expectPreviewVersion, changes })` changes how proposals
preview without changing the document or undo history. `session.withdrawProposals({ expectVersion,
ids })` settles accepted proposals as plain text and removes rejected or undecided ones, so later
rounds search the text shown by the preview.

Read the registry with `session.getProposals()` or observe it with `session.onProposalChange()`.
Opening another document clears the registry. Use `proposalRevisionPreview(snapshot)` from
`@betteroffice/docx/yrs` as the layout render environment's `revisionPreview` to display decisions.

## Comment ranges

`session.setCommentRanges(commentId, ranges)` replaces an existing comment's sticky anchors while
preserving its metadata. Ranges may span paragraphs or address separate stories; each must be
nonempty, ordered, and within existing paragraphs. Invalid input throws before changing the comment.

Reanchoring joins local undo capture. `saveYrsDocx(session)` writes the current ranges; a host that
removes all commented text must choose a surviving range or remove the comment.

## Edit batches

Read targets with their session version, then apply all steps atomically against that version.
See [version-checked DOCX batches](https://docs.betteroffice.dev/docs/javascript#edit-docx-in-version-checked-batches)
for operations, offsets, limits, and typed refusals.

## Paragraph anchors

Session paragraph keys identify paragraphs within a collaborative session; persisted anchors identify
saved paragraphs by package part and OOXML paragraph ID. See
[DOCX paragraph anchors](https://docs.betteroffice.dev/docs/javascript#docx-paragraph-anchors)
for saving, reopening, resolving, and assigning IDs.

## Structured export

For `exportDocxStructured` and `exportDocxMarkdown`, see
[structured content](https://docs.betteroffice.dev/docs/javascript#export-docx-as-structured-content)
for anchored JSON or Markdown, revision views, story selection, and live-session exports.

For `exportDocxStructuredWithPages`, see
[page fragments](https://docs.betteroffice.dev/docs/javascript#page-fragments) for font requirements,
layout maps, and page geometry.

Deprecated: `collectHeadings` from `@betteroffice/docx/utils`; use `session.headings(story)` instead.

## Content controls

`listDocxContentControls` and `findDocxContentControls` inspect controls in DOCX bytes.
See [content controls](https://docs.betteroffice.dev/docs/javascript#fill-docx-content-controls)
for session discovery, version-checked fills, and supported control types.

## Compare documents

`compareDocx` tracks whole body paragraphs, text edits and supported run formatting
changes between two DOCX files. Moves appear as deletions and insertions.
The redline lists the fonts of both files.
See [DOCX comparison](https://docs.betteroffice.dev/docs/javascript#compare-docx-files-into-tracked-changes)
for supported inputs, attribution, and refusal behavior.

## Collaboration

`CollaborationProvider` from `@betteroffice/docx/collaboration` connects a replica to a binary
transport. See the [collaboration guide](https://docs.betteroffice.dev/docs/collaboration)
for shared state, transport wiring, checkpoints, and deployment.

## Editor plugins

For React host extensions, use the
[DOCX plugin API](https://docs.betteroffice.dev/docs/javascript#host-docx-editor-plugins).

Deprecated: `EditorPluginCore`, `PluginPanelProps`, `PanelConfig`, and `SidebarItemContext` from
`@betteroffice/docx/plugin-api`; use `defineDocxPlugin` and `plugins` from `@betteroffice/docx-react`.

## Fonts for custom adapters

See [font setup](https://docs.betteroffice.dev/docs/packages#fonts) for the font packages and the optional packs.
For browser font loading, `createFontLoadScope()` from `@betteroffice/docx/utils` isolates each
editor's load notifications. `registerDocumentFaces(faces, scope)` registers embedded faces and
returns their CSS family aliases when documents use different bytes under the same family name.
Release the scope with `scope.dispose()` when its editor is removed.

## Documentation

- [JavaScript guide](https://docs.betteroffice.dev/docs/javascript)
- [Collaboration guide](https://docs.betteroffice.dev/docs/collaboration)
- [Package guide](https://docs.betteroffice.dev/docs/packages)
- [React editor on npm](https://www.npmjs.com/package/@betteroffice/docx-react)
- [Locale strings on npm](https://www.npmjs.com/package/@betteroffice/docx-i18n)
- [Repository](https://github.com/openooxml/betteroffice)
