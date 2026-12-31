---
'@betteroffice/rust-crates': minor
---

**Breaking:** `GlyphRunPrimitive` in the DOCX layout crate has the new public field `small_caps_scale`, and `GlyphRunHead` in the text crate has `small_caps`. Set them to `None` and `false` in struct literals to keep the previous result.
