---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': minor
---

A pasted table with tracked cells is drawn with its marks. **Breaking:** In `betteroffice-docx-layout`, revision marks, `modern_effects`, `inline_sdt_widget` and `leader_glyphs` are structs, the marks, widgets and leaders refuse malformed input, and `SdtGroup::properties` is gone.
