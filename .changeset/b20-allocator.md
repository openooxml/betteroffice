---
'@betteroffice/xlsx-native': patch
'@betteroffice/rust-crates': patch
---

The xlsx native binding and both the `xlsx` and `betteroffice-redact` CLIs now use mimalloc, as the docx and pptx bindings already do.
