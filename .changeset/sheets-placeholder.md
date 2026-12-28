---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Formulas that Google Sheets exports as `IFERROR(__xludf.DUMMYFUNCTION("..."), value)` give that value, as in Excel, when it is a number, a text or a logical. Formulas that read such a cell recalculate after an edit instead of keeping their old value.
