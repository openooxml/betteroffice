# betteroffice-xlsx-pdf

The PDF backend for [betteroffice-xlsx-render](https://crates.io/crates/betteroffice-xlsx-render)
display lists, without a rasterizer. It shapes and places text with
[ooxml-text](https://crates.io/crates/betteroffice-ooxml-text), paints the
display list with [ooxml-pdf](https://crates.io/crates/betteroffice-ooxml-pdf),
and has no dependency on tiny-skia or the raster backend, so it compiles for
`wasm32-unknown-unknown` and ships in the browser workbook.

```rust
use xlsx_pdf::{PageGeometry, SheetPdfPainter};

let mut painter = SheetPdfPainter::default();
painter.paint_print_page(&frame, geometry, &links, 0, &fonts, &images)?;
let (document, warnings) = painter.finish();
```

Reachable from [betteroffice-xlsx](https://crates.io/crates/betteroffice-xlsx)
through its `pdf` feature, which no longer requires `raster`.

Part of [BetterOffice](https://betteroffice.dev). Apache-2.0.
