---
'@betteroffice/agents': minor
---

Adds the `office_create` MCP tool, enabled by default except in `--read-only` mode, to create blank DOCX, XLSX and PPTX documents. `office_files` now reports `path: null` for unsaved documents.

**Breaking:** `office_files` can return `null` for `open[].path`, so check for `null` before using the path.
