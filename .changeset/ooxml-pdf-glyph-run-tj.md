---
'@betteroffice/rust-crates': patch
---

The shared PDF writer now positions each line of a glyph run with one text matrix and TJ adjustments, so PDFium extracts words and line breaks in table cells correctly.
