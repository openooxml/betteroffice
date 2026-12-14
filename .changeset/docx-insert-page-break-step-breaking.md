---
'@betteroffice/docx': minor
---

**Breaking:** The new `insertPageBreakAfter` variant of `DocxEditStep` has neither `expect` nor `suggest`, so check each property with `in` before reading it.
