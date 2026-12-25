---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Workbooks whose rows or cells carry no reference, as some exporters write them, open and save with every row. Rows were read over each other before.
