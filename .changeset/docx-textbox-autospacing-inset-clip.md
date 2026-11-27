---
"@betteroffice/docx": patch
"@betteroffice/rust-crates": patch
---

Fixes DOCX text boxes to suppress `beforeAuto` spacing on the first paragraph, inset text by half the outline width, and clip overflow when `autoFit` is `none`.
