---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`MMULT`, `SERIESSUM` and `INDEX` read a whole array constant such as `{1,2;3,4}` when the call fills the cell, its other arguments are numbers or cells, and the places of `INDEX` are 1 or more. Before, `MMULT` and `SERIESSUM` could silently use its first value only.
