---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`MMULT` gives `#VALUE!` for a cell that is blank or holds a text or a logical value, as in Excel. Before, an array formula read it as a number. `SERIESSUM` refuses a logical value, and 0 to the power of 0 in it is `#NUM!`.
