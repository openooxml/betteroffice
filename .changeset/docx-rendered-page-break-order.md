---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Saved DOCX files keep run properties first in runs that start after a rendered page break, so Word reads their formatting.
