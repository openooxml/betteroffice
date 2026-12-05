---
'@betteroffice/rust-crates': minor
---

PNG renders that used to fail on a missing font now draw a fallback and list it in `substitutions`; `RenderOptions { fonts: FontPolicy::Strict }` restores the error. Adds `fonts_used()` on `Document`, `Presentation` and `Workbook`.
