---
'@betteroffice/vsdx': patch
'@betteroffice/rust-crates': patch
---

VSDX uses engine glyph outlines by default for registered fonts on screen and in PNG exports. Shaped text shares spacing and positions with wrapping and carets. New public Rust glyph-run items are hidden and internal to the diagram raster crate, not a stable interface.
