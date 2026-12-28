---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`INDEX` over a single row or column takes 0 or nothing for the other index, so `INDEX(B3:D3,,2)` gives the second value. Before, it was `#REF!`. A negative index gives `#VALUE!`, as in Excel.
