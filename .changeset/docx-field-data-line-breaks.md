---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Saving an edited DOCX keeps field data (`w:fldData`), such as citation data, when it holds Windows line breaks, and no longer rewrites the other paragraphs.
