---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX page margins, page size, columns and line-number distance written as a decimal number of twips are now read the way Word reads them instead of falling back to the default.
