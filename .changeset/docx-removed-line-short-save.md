---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

When a DOCX line that holds a page number or another field is removed, by a decision on a suggestion or by deleting it, more saves take out just that line and leave the section ends, bookmarks and comments of the others as they are.
