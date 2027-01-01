---
'@betteroffice/docx': minor
'@betteroffice/docx-react': minor
'@betteroffice/docx-i18n': minor
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': minor
---

In the worker-based DOCX editor, the table menu now sets the vertical alignment and no-wrap of all selected cells, and Table Properties sets each of their margins; `setTableProperties` takes them as `cells`. Turning no-wrap off also overrides the table style, and saved files keep it.
