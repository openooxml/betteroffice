---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`SUMIF`, `SUMIFS`, `AVERAGEIF`, `AVERAGEIFS`, `MAXIFS` and `MINIFS` pass on an error in a cell that matches, as Excel does. A criterion such as `"#N/A"` or `"<>#N/A"` picks or skips that error; `COUNTIF` counts it.
