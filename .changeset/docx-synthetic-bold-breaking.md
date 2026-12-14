---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-ooxml-raster`, `CachedGlyph` can no longer be built with a struct literal, so get it from `GlyphCache::lookup`, whose path builder must now be `Fn` instead of `FnOnce`.

**Breaking:** Add `synthetic_bold` to `betteroffice-docx-layout`’s `GlyphRunPrimitive` literals.

**Breaking:** For `betteroffice-docx-edit`’s `wasm::EditSession::outline_glyph_json` and `betteroffice-docx-layout`’s `outline_glyph_json` on `wasm32`, pass `None` as the third argument (`synthetic_bold: Option<bool>`) to preserve previous behavior.
