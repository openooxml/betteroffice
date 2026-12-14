---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-docx-layout` and `betteroffice-docx-edit`, pass six arguments to `echo_glyph_set_json` by adding `language` before `alphabet` (after it on `wasm::EditSession`) and `known` last, and add `auto_space_off` to `EchoRunFacts` literals in `betteroffice-docx-layout`.
