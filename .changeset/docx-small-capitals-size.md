---
'@betteroffice/docx': minor
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Small capitals in DOCX documents are drawn in the font of the page and at their own size, on screen, in PDFs and in page images. Apps that paint glyph runs themselves take `smallCapsScale` percent of `size` where it is set.
