# @betteroffice/pptx-react

React presentation editor with a slide canvas, slide strip, formatting toolbar, and keyboard editing.
The engine runs in a Web Worker by default, with promise-returning reads and exports.

## Install

```bash
bun add @betteroffice/pptx-react react react-dom
```

Browsers: Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.

Peer dependencies: `react` and `react-dom`, version 18 or 19; the PPTX core is a package dependency.

## Usage

```tsx
import { useState } from 'react';
import { PptxEditor } from '@betteroffice/pptx-react';

export function Editor({ onSave }: { onSave: (bytes: Uint8Array) => void }) {
  const [file, setFile] = useState<File | null>(null);
  return (
    <>
      <input type="file" accept=".pptx" onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
      <div style={{ height: 600 }}>
        <PptxEditor
          file={file}
          fileName={file?.name ?? 'report.pptx'}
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
Pass `fonts={[{ family: 'Inter', data: fontBytes }]}` or `fonts={[{ family: 'Inter', src: '/Inter.ttf' }]}` for custom fonts.
With `legacySyncApi` or `experimentalWorkerOpen={false}`, pass `fonts={[{ family: 'Inter', bytes: fontBytes }]}`.
Without `fonts`, the default editor uses the faces in `@betteroffice/fonts`, which is
installed with this package, also with `readOnly`. On screen, the deprecated `legacySyncApi` editors and viewer,
`experimentalWorkerOpen={false}` and the fallback without a worker use only the fonts you pass.
In the browser, font packs that are not installed load from jsDelivr;
[turn that off](https://docs.betteroffice.dev/docs/fonts#font-network-access) with `configureFontCdn`. Byte faces supply a family name and the bytes of a TTF or
OTF file, for example fetched from your server or loaded with `loadBundledFontBytes` from
[`@betteroffice/fonts`](https://www.npmjs.com/package/@betteroffice/fonts).
The deprecated bundled face descriptor from `@betteroffice/fonts` still works. The editor decodes it in its
worker without loading the main-thread decoder. The face serves the font it substitutes
(`face.metricCompatWith`, here Arial), or its own family when it substitutes none. `baseUrl` is where you self-host the font assets; omit it
when your bundler emits the package's assets:

```tsx
import { resolveMetricCompatFace } from '@betteroffice/fonts';

const arial = resolveMetricCompatFace('Arial', false, false)!;
<PptxEditor file={file} fonts={[{ face: arial, baseUrl }]} />
```

## Key options

The exported `PptxAsyncEditorProps` type describes the default editor props. All props below are optional.

| prop | type | description |
| --- | --- | --- |
| `file` | `ArrayBuffer \| Uint8Array \| Blob \| File \| null` | Presentation to open. Pass `null` or omit `file` to show the file prompt. |
| `fileName` | `string` | Download name. Defaults to `presentation.pptx`. |
| `fonts` | `ReadonlyArray<FontDefinition \| PptxFontFace \| PptxBundledFont>` | Supply font faces as `{ family, data }` or `{ family, src }`. `PptxFontFace` and `PptxBundledFont` entries are deprecated. |
| `readOnly` | `boolean` | Block user edits while retaining navigation and selection; clicking a link follows it. |
| `initialSlide` | `number` | Initial slide, numbered from 1 and clamped to the deck. |
| `className` | `string` | Class for the editor container. |
| `style` | `CSSProperties` | Inline styles for the editor container. |
| `initialZoom` | `number` | Initial zoom scale from 0.1 to 5; omitted, the slide fits the stage. |
| `loadingIndicator` | `ReactNode` | Shown while the presentation opens. |
| `i18n` | `PptxAsyncEditorProps['i18n']` | UI translations from `@betteroffice/pptx-i18n`. |
| `onReady` | `(api: PptxAsyncEditorApi) => void \| (() => void)` | Receive the async API; optionally return cleanup. |
| `onChange` | `(snapshot: DeckSnapshot) => void` | Receive deck snapshots after changes. |
| `onDocumentChange` | `(change: PptxDocumentChange) => void` | Receive `{ version }` after a committed edit, alongside `onChange`. |
| `onError` | `(error: Error, info?: { recoverable: boolean }) => void` | `info.recoverable` is `true` when the editor can keep working. |
| `onSave` | `(bytes: Uint8Array) => void` | Receive saved bytes; omitted, saving downloads the file. |
| `downloadOnSave` | `boolean` | Download a copy on UI saves. Defaults to `true` only without `onSave`. |
| `onSaveRequest` | `() => boolean \| void \| Promise<boolean \| void>` | Intercept toolbar and keyboard saves; return `true` to continue. |
| `autosave` | `boolean \| AutosavePolicy` | Save after a quiet period; omitted is off, `false` pauses. Never downloads and stores no preference. |
| `onSaveState` | `(state: AutosaveState, info: AutosaveInfo) => void` | Receive `idle`, `dirty`, `saving`, `saved` and `error` for host chrome. |
| `onLinkClick` | `(link: PptxLink, event: MouseEvent<HTMLElement>) => void` | Called before a link in slide text is followed; `event.preventDefault()` cancels it. |
| `toolbar` | `ReactNode` | Replace built-in controls; `null` removes them. |
| `showToolbar` | `boolean` | Show the toolbar region; defaults to `true`. |
| `showSlidePanel` | `boolean` | Show the slide panel; defaults to `true`, and it still appears while a proposal is previewed. |
| `showNotes` | `boolean` | Show the speaker notes field; defaults to `true`. |
| `collaboration` | `PptxAsyncCollaborationOptions` | Shared seed, replica callback, and presence options. |
| `plugins` | `readonly PptxPlugin[]` | Host-owned tools, panels, and overlays. |
| `pluginGrants` | `Readonly<Record<string, PptxPluginGrant>>` | Permissions keyed by plugin ID. |
| `onPluginError` | `(error: PptxPluginError) => void` | Receive isolated plugin failures. |

`FontDefinition` comes from `@betteroffice/fonts`.
`PptxFontFace` and `DeckSnapshot` are exported by `@betteroffice/pptx`; editor and plugin types are
exported by `@betteroffice/pptx-react`. `ReactNode` is a React type.

Omit `legacySyncApi` and `experimentalWorkerOpen` to use the default async editor.
`legacySyncApi` enables the synchronous API on the in-thread engine. Both deprecated
props stay available through 0.x and are planned for removal in 1.0.0.

## Editor API

`onReady` receives `PptxAsyncEditorApi`. Await `save()` to serialize the presentation (`saveAsync()` is a
deprecated alias), and await
`handleAsync()` for asynchronous document access, including `snapshot()`, `exportStructured()`, and
`exportMarkdown(options?, markdownOptions?)`. Reads and exports through that access object return
promises. Both export methods are also available directly on the API. Work that cannot run against
its input or target rejects with `PptxCommandAdmissionError`.

`flushPendingInput()` waits for accepted input. `goToSlide(slide)` and `selectText(target)` return
promises; slide numbers are 1-based and text offsets use UTF-16. `getPositionAtPoint(clientX, clientY)`
asynchronously returns a hit on the current slide or `null` outside slide content.

Finish pointer gestures before workflows that flush input. Keep the API tied to the mounted
presentation; replacing or closing the document invalidates its access.

## Saving

The toolbar and Ctrl/Cmd+S invoke `onSaveRequest` before serialization. Its result is awaited:
`true` continues saving, while `false` or `void` handles or cancels the request. If saving continues,
`onSave` receives the bytes, and the editor downloads the file using `fileName` when `downloadOnSave`
is `true` (the default without `onSave`).

On the default async API, `api.save()` skips `onSaveRequest` and never downloads; it returns the bytes and hands them to `onSave`.

### Autosave

`autosave` runs that same `api.save()` after the host's quiet period: `idleMs` after the last change
and at the latest `maxMs` after the first unsaved one (`autosave={true}` takes 2000 and 60000).
`onSave` receives the bytes, nothing downloads, and autosave does not run `onSaveRequest`;
`autosave={false}` pauses and keeps changes pending. `onSaveState` reports `idle`, `dirty`, `saving`, `saved`
and `error` with `{ at, bytes?, version?, error?, failures? }`; render the status yourself, keep the
preference yourself. One save runs at a time, a failure retries with backoff up to `maxRetries`, and
unmounting drops unsaved changes, so call `save()` first to keep them.

Autosave runs on the default worker editor only, stays off during collaboration and while read-only, and needs `onSave`.

`saved` means the bytes reached `onSave` (the upload is the host's), and a manual `save()` does not clear `dirty`.

## Toolbar

The toolbar composition API can change in minor releases. `api.commands` is shared by the
built-in controls and host toolbar parts. Replace controls with
`toolbar`, or hide the region with `showToolbar={false}`.
See [Compose the PPTX toolbar](https://docs.betteroffice.dev/docs/javascript#compose-the-pptx-toolbar)
for composition, external controls, command state, and overflow.

Deprecated: prop-based `EditorToolbar` and `Toolbar` usage is replaced by command-mode controls;
use `EditorToolbar` with `mode="commands"`.

## Plugins

`definePptxPlugin` defines tools installed through `plugins`, with permissions supplied by
`pluginGrants`. This plugin API can change in minor releases.
See [Host PPTX editor plugins](https://docs.betteroffice.dev/docs/javascript#host-pptx-editor-plugins)
for panels, overlays, lifecycle, permissions, and error handling.

Plugins read `snapshot.focused` and `snapshot.locale`, and receive
`focus-change` and `locale-change`. Focus covers the document surface; docked panels
and toolbar controls are outside. Locale is the canonical `i18n._lang`, defaulting to `en`.
`geometry.viewport` is the visible document area in overlay-layer pixels;
`viewport-change` reports scroll, resize, or zoom changes, with `null` when no layout is shown.

Granted mutating built-in commands require `document: "write"`. A trusted `click`, `keydown`,
or `pointerup` in the plugin's own UI, including its contributed toolbar buttons, admits
that plugin's mutating calls until the event finishes dispatching, including the handler
and microtasks queued before it settles, whichever of the plugin's code paths makes them.
Another plugin's calls and calls after the window closes refuse with `unsupported-policy`.

`geometry.getAnchorGeometry(target)` accepts a `PptxGeometryTarget`: `selection`, or `range`
with `version`, `slideId`, `shapeId`, `storyId`, `anchor`, and `focus` in UTF-16 story offsets.
Selection anchors are live-only: a retained context whose selection has changed, including direction,
returns `layout-unavailable`; use a range target to keep a position.
Its `PptxAnchorGeometryResult` returns line rectangles, a focus-end anchor (a caret with
empty `rects` when collapsed), and the slide's `pageRect` in overlay pixels, plus `version`
and `layoutId`. Failures are `stale-version`, `missing-target`, or `layout-unavailable`.
A layout that is no longer presented answers `layout-unavailable` before anything else; then a range from another version answers `stale-version`; then a missing selection answers `missing-target`, and a target on another slide or a slide without displayed bounds answers `layout-unavailable`.
Shape and slide selections return their bounds. `readAnchorGeometries(targets)` returns
the same answers in order as a promise, without pending results. Both APIs are experimental.

## Version-checked edit batches

`readContent`, `findText`, `validateEdits`, and `applyEdits` on the editor API return promises and run
after pending input. See [Edit PPTX in version-checked batches](https://docs.betteroffice.dev/docs/javascript#edit-pptx-in-version-checked-batches)
for requests, atomicity, and typed refusals.

## Review agent proposals

Call `proposeChanges({ agentId, note, edits })` on the editor, and `readProposals()` to list what is open.
Pending proposals appear on the canvas with text differences, shape bounds, and speaker-note diffs.
The review controls preview, accept, or reject a group; acceptance creates one undo step.

Escape or **Edit slide** exits review mode. Saving, PNG export, and presentation mode use committed
content. Pending proposals stay in the session; accepted edits are saved and synchronized.

## Collaboration

Pass `collaboration` to co-edit a deck; `onReplica` receives an async replica or `null` on cleanup.
Set `roomId` when switching rooms and seed peers from the same update. Omit `clientId` to generate
one for each opened session.
See the [collaboration guide](https://docs.betteroffice.dev/docs/collaboration) for transport setup.

## Browser integration

Mount the editor in the browser with a container of explicit height. Frameworks that render on the
server should load the editor client-side with server rendering disabled. See [hosting](https://docs.betteroffice.dev/docs/migrating-to-0-5#hosting) for
worker, chunk and CSP needs.

## Documentation

- [JavaScript guide](https://docs.betteroffice.dev/docs/javascript)
- [Collaboration guide](https://docs.betteroffice.dev/docs/collaboration)
- [Package guide](https://docs.betteroffice.dev/docs/packages)
- [PPTX core: @betteroffice/pptx](https://www.npmjs.com/package/@betteroffice/pptx)
- [UI translations: @betteroffice/pptx-i18n](https://www.npmjs.com/package/@betteroffice/pptx-i18n)
- [Repository](https://github.com/openooxml/betteroffice)
