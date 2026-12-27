---
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/rust-crates': minor
---

`compareDocx` and `compare_docx` now track supported run formatting changes on shared body text by default. The `changes` list contains only text edits and can be empty, with formatting changes reported in `formatting-change` diagnostics.
