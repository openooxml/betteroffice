---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Formulas that name a defined name of their own workbook as `[0]!Name` are now calculated and follow an edit, instead of keeping the saved result.
