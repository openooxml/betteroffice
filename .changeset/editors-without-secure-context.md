---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/pptx': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/agents': patch
---

The DOCX and PPTX editors open and save on pages served over plain HTTP, where browsers offer no `crypto.randomUUID` or `crypto.subtle`. Copying cells in the XLSX editor there reports that the clipboard is unavailable instead of throwing.
