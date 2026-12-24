---
'@betteroffice/agents': patch
---

`merge_cells` in `docx_edit` no longer keeps the plain blank paragraph of an empty cell unless nothing else is left, and adds up cell widths written in twips. References to dropped paragraphs end.
