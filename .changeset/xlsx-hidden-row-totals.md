---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`SUBTOTAL` 101 to 111 and `AGGREGATE` with options 1, 3, 5 and 7 leave out hidden rows, as Excel does. `SUBTOTAL` 1 to 11 leaves out rows the sheet's own filter hides. Rows hidden by a table's filter still count there.
