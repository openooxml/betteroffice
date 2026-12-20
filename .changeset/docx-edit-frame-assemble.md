---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX frame delta encoding assembles the header, records, string table and data section into one buffer instead of prepending and copying the data twice.
