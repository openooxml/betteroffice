---
'@betteroffice/docx': minor
---

**Breaking:** `DocxEditStep` gains `insertPageBreakAfter`, which has no `expect`, so check `'expect' in step` before reading it and handle the new `op` in exhaustive switches.
