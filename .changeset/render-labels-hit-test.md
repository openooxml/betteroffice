---
'@betteroffice/rust-crates': minor
---

Adds `RenderOptions.labels`, which draws short ids such as `p12` on DOCX, PPTX and XLSX PNG renders, and `RenderedPng::hit_test`, which maps a pixel to an edit anchor. Labels are opt-in; every render now returns `regions`.
