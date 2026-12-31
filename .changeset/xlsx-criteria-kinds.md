---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Conditions in `COUNTIF`, `SUMIF` and their relatives find the cells Excel finds: `TRUE` is not 1, `">0"` counts numbers only, `""` also finds an empty text from a formula, and dates such as `">=7/31/2023"` are read.
