---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': minor
'@betteroffice/rust-crates': minor
---

`Document.read_pages` in Python and `Document::read_pages` in Rust read the text, tables, pictures and chart values that stand on each page of a DOCX, without drawing it. Text inserted with tracked changes now shows inside a text box.
