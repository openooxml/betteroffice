---
'@betteroffice/docx': minor
'@betteroffice/rust-crates': patch
'@betteroffice/docx-native': patch
---

Adds `insertPageBreakAfter` to `validateEdits` and `applyEdits`, reusing the target paragraph when it has no inline content. The native Rust package refuses the step because it cannot save an inserted page break.

**Breaking:** `insertPageBreakAfter` lacks `expect`, so narrow `DocxEditStep` by `op` before reading it.
