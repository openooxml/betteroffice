---
'@betteroffice/rust-crates': patch
---

**Breaking:** `betteroffice-ooxml-raster`’s `CachedGlyph` has a private field, so use `GlyphCache::lookup` with an `Fn` path builder.

**Breaking:** Add `synthetic_bold` to `betteroffice-docx-layout`’s `GlyphRunPrimitive` literals.

**Breaking:** For `betteroffice-docx-edit`’s `wasm::EditSession::outline_glyph_json` and `betteroffice-docx-layout`’s `outline_glyph_json` on `wasm32`, pass `None` as the third argument (`synthetic_bold: Option<bool>`) to preserve previous behavior.
