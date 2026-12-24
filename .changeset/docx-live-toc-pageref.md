---
'@betteroffice/docx': minor
'@betteroffice/docx-react': minor
'@betteroffice/docx-i18n': minor
'@betteroffice/docx-native': minor
'@betteroffice/python-docx': minor
'@betteroffice/rust-crates': minor
---

Contents page numbers can be updated through `DocxEditorRef.refreshPageNumbers()` and the right-click menu, as one undoable edit. A linked contents line now holds its number as one unit and keeps its reference when edited and saved. Comments ending behind a one-line contents now save correctly.
