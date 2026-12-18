---
'@betteroffice/rust-crates': patch
---

DOCX saves with `SessionSaveOptions.source_paragraphs` now return an error when a selected paragraph would lose a range boundary, such as the start or end of a permission range. The default save keeps permission ranges.
