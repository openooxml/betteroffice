---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Saving no longer fails when a non-ASCII character immediately follows `rId` in a relationship ID stored in UTF-8.
