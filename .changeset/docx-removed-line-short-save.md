---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

When a DOCX line with a page number, a date or a cross-reference is removed, by a decision or by deleting it, more saves take out just that line and leave the section ends, bookmarks and comments of the others as they are.
