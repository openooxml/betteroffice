---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

As soon as a filter is on, that of the sheet or of a table, totals such as `SUBTOTAL(9,Sales[Amount])` leave out every hidden row of the sheet, as in Excel. In Rust `Table` says whether it is filtered.
