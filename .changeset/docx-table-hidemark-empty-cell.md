---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

An empty table cell that hides its end-of-cell mark no longer reserves a line of text, so spacer rows take only their cell margins and row heights, as in Word.
