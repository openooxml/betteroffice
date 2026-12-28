---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`MATCH`, `VLOOKUP` and `HLOOKUP` with a blank lookup value look for the number 0, as Excel does. Before, they also stopped at `FALSE` and at an empty text.
