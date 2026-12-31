---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`GCD` and `LCM` read numbers and dates written as text in cells, and `LCM(4,E1)` with a blank E1 is 4, as in Excel.
