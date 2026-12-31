---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Adding an item to a repeating section with a group of shapes gives the copied group a drawing number of its own when the document is saved, so both groups keep their texts when the file is changed again.
