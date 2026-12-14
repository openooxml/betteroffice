---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx`, `betteroffice-xlsx` and `betteroffice-pptx`, add `fonts` to `RenderOptions` literals or use `..Default::default()`, and add `substitutions` to `RenderedPage` (DOCX) and `RenderedPng` (XLSX and PPTX) literals.
