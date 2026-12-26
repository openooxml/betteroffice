---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`MMULT`, `SERIESSUM` and `INDEX` read a whole array constant like `{1,2;3,4}` when the call is the whole formula of an ordinary cell and its other arguments are numbers or cells. Before, `MMULT` and `SERIESSUM` could silently use its first value only.
