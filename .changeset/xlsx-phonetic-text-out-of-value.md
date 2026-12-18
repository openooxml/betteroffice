---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Cells with phonetic (furigana) text now read as their base text in formulas, lookups, search and the grid; the phonetic runs are kept on save. A collaborative snapshot of such a workbook from an earlier version is refused with an error; reopen the file.
