# @betteroffice/vsdx

In-development VSDX parsing, editing, and rendering through a Rust/WebAssembly engine.
A VSDX document is a ShapeSheet model: every cell holds a formula and a cached value, and
lengths are inches.

## Usage

Render the first page of a diagram onto a browser canvas:

```ts
import { initWasm, openDiagram, paintPage, sizeCanvasForPage } from '@betteroffice/vsdx';

export async function renderFirstPage(
  bytes: Uint8Array,
  fontBytes: Uint8Array,
  canvas: HTMLCanvasElement,
) {
  await initWasm();
  const diagram = openDiagram(bytes, {
    fonts: [{ family: 'My Sans', bytes: fontBytes }],
  });
  try {
    const page = diagram.layoutPage(0);
    const dpr = window.devicePixelRatio;
    sizeCanvasForPage(canvas, page, dpr);
    const context = canvas.getContext('2d');
    if (!context) throw new Error('Canvas 2D is unavailable');
    await paintPage(context, page, dpr);
  } finally {
    diagram.dispose();
  }
}
```

`openDiagram` returns a `DiagramHandle` for reads, edits, layout, and `save()`. Pages are
zero-based. `initWasm()` must resolve before any other call; browser hosts can omit the input,
Node hosts pass the WASM bytes.

## Entry points

| entry point | description |
| --- | --- |
| `initWasm(input?)` | Initialize WebAssembly before opening a document. |
| `openDiagram(bytes, options?)` | Open a `DiagramHandle`. Options are `fonts`, `clientId`, `initialUpdate`. |
| `sizeCanvasForPage(canvas, page, dpr, scale?)` | Set canvas backing dimensions and CSS size for a page. |
| `paintPage(context, page, dpr?, scale?, options?)` | Paint a display list asynchronously onto a canvas. |
| `decodeFontFace(bytes, ...)` | Decode a packed font with the engine. |
| `canvasPointToModel`, `modelPointToCanvas` | Convert between canvas and page coordinates. |

The React editor in [`@betteroffice/vsdx-react`](https://github.com/openooxml/betteroffice/tree/main/packages/vsdx-react)
manages rendering and user input. The package is not published yet.
