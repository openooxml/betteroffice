---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-ooxml-raster`, `CachedGlyph` can no longer be built with a struct literal, and `GlyphCache::lookup` now takes an `Fn` path builder instead of `FnOnce`.

**Breaking:** Add `synthetic_bold` to `betteroffice-docx-layout`’s `GlyphRunPrimitive` literals.
