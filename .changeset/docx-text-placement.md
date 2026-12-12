---
'@betteroffice/rust-crates': patch
---

`docx_layout::text_placement` now holds the DOCX text shaping and glyph placement that the raster painter uses, so other outputs can place glyphs with the same code. Rendered PNGs are unchanged.
