---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

A DOCX line that carries an invisible note reference (for example one with number format none) now keeps the same height each time the document opens, when one of the fonts it can fall back to is available.
