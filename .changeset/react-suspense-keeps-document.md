---
'@betteroffice/docx-react': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/pptx-react': patch
---

`DocxEditor`, `XlsxEditor` and `PptxEditor` keep the open document, with everything typed into it, while a React `Suspense` boundary around them shows its fallback. Autosave goes on meanwhile.
