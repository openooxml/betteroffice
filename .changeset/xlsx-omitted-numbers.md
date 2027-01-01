---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

An argument left out of `AVERAGE`, `MIN`, `COUNT`, `MEDIAN`, `STDEV` and similar functions counts as 0, as in Excel: `AVERAGE(1,)` is 0.5.
