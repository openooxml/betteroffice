---
'@betteroffice/agents': minor
---

Expose the engine choice and a format-agnostic open; name the result types; add Markdown export to each handle.

**Breaking:** `XlsxAgentWorkbook.readCells` now requires `this: OfficeDocument`, so call `workbook.readCells(...)` or bind it to the workbook.
