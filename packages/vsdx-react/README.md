# @betteroffice/vsdx-react

React VSDX editor and viewer: a ribbon, shape and stencil galleries, page tabs, a zoom status
bar, in-place text editing, connectors, and save.

## Install

This package is not published yet. Use it from this repository's workspace.

Peer dependencies: `react` and `react-dom` 18 or 19.

Browsers: Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.

## Usage

```tsx
import type { VsdxFontFace } from '@betteroffice/vsdx';
import { VsdxEditor } from '@betteroffice/vsdx-react';

export function Editor({ file, fonts }: { file: Uint8Array; fonts: VsdxFontFace[] }) {
  return <VsdxEditor file={file} fonts={fonts} />;
}
```

`fonts` is required: the editor registers each face with the engine. Styles are applied inline;
there is no stylesheet to import.

## Props

All props are optional except `fonts`.

| prop | description |
| --- | --- |
| `file` | VSDX bytes to open. Omit to show the empty editor. |
| `fonts` | Font faces (`{ family, bold?, italic?, bytes }`) the engine lays text out with. |
| `clientId` | Replica id for the document session. |
| `collaboration` | `{ clientId, initialUpdate?, onReplica?, presence? }` for a shared session. |
| `i18n` | Overrides merged over the English UI strings. |
| `className` | Class on the editor root element. |
| `onReady` | Receives `{ handle, refresh }`; `handle.save()` returns the edited bytes. |
| `onChange` | Called after a committed edit. |
| `onError` | Called with an error the editor catches. |
| `leftPanel`, `rightPanel`, `statusBar` | Replace the default panels and status bar. |
