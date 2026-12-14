---
"@betteroffice/xlsx": minor
---

**Breaking:** Some `XlsxEditOperation` and `XlsxEditStep` variants lack `target`, so check `'target' in step` before reading `step.target`.
