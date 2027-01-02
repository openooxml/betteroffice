---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Defaults DOCX bodies without `w:sectPr` to A4 with 3.17 cm left and right margins and a 312-twip line grid, and uses 3.17 cm side margins when `w:pgMar` is omitted.
