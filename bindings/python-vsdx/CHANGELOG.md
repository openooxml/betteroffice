# @betteroffice/python-vsdx

## 0.1.3

### Patch Changes

- 4f1f613: Each package brings the licence notice of Hyperfly, a library its engine is built with.

## 0.1.2

### Patch Changes

- 9f3b177: VSDX diagrams render faster when shapes inherit many ShapeSheet rows.
- 5db4f61: VSDX pages render faster, especially those with many connectors.

## 0.1.1

### Patch Changes

- bfaa2b6: The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.

## 0.1.0

### Minor Changes

- 750cbbb: Adds opt-in PNG export through `render_png({"page": 0}, scale=1.0)`. Use a zero-based page target and read `Png.bytes`, dimensions and skipped images, or call `Png.write(path)`.

### Patch Changes

- ad45f86: Adds opt-in `decode_font_face` calls for zstd and woff2t font pack faces. Rust facades expose the shared `betteroffice-fonts` decoder as `fonts`; Python returns font bytes and an optional transformed payload.
