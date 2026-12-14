---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx`, `betteroffice-xlsx` and `betteroffice-pptx`, use `..Default::default()` in `RenderOptions` literals for font fallback or set `fonts: FontPolicy::Strict` to keep the previous missing-font errors.

**Breaking:** Add `substitutions` to `RenderedPage` (DOCX) and `RenderedPng` (XLSX and PPTX) literals.
