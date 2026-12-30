---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`AGGREGATE` calculates functions 18 and 19, `PERCENTILE.EXC` and `QUARTILE.EXC`. They gave `#VALUE!` before. A missing or surplus argument of functions 14 to 19 is `#VALUE!` with every option, and so is an error as the percentile or quartile.
