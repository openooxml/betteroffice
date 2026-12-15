---
'@betteroffice/rust-crates': patch
---

**Breaking:** For `betteroffice-docx-edit`’s `wasm::EditSession::outline_glyph_json` and `betteroffice-docx-layout`’s `outline_glyph_json` on `wasm32`, pass `None` as the third argument (`synthetic_bold: Option<bool>`) to preserve previous behavior.
