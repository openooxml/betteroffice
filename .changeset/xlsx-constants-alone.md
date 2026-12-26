---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`MMULT`, `SERIESSUM` and `INDEX` read a whole array constant like `{1,2;3,4}` when the call is the whole formula of an ordinary cell and its other arguments are numbers or cells. `INDEX` needs a row and a column if the constant has several of both.
