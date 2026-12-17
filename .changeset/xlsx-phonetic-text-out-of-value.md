---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

A cell with phonetic (furigana) text now reads as its base text, so formulas, lookups, search and the grid no longer see the reading appended. The phonetic runs stay in the saved file.
