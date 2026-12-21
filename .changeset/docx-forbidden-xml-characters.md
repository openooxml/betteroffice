---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX edits now drop characters XML cannot represent, so pasting text with form feeds leaves the caret after the inserted text and the document saves correctly. Saved modifier names also omit these characters.
