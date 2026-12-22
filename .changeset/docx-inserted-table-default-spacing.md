---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

New tables and rows in opened DOCX files now use the document's default paragraph spacing immediately, so rows keep their height after saving and reopening.
