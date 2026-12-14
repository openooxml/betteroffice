---
'@betteroffice/docx': minor
---

**Breaking:** `DocxEditStep` gains `insertPageBreakAfter`, which has no `expect` or `suggest`, so handle the new `op` in exhaustive switches and check `'expect' in step` before reading `expect` and `'suggest' in step` before reading `suggest`.
