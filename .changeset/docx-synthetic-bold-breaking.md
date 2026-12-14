---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-ooxml-raster`, use `GlyphCache::lookup` with an `Fn` path builder because `CachedGlyph` now has a private field, pass `synthetic_bold` as the third argument to `betteroffice-docx-edit`’s `EditSession::outline_glyph_json`, and add `synthetic_bold` to `betteroffice-docx-layout`’s `GlyphRunPrimitive` literals.
