---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Workbooks whose rows carry no number, as some exporters write them, open with every row in its place. Before, each of them was read as the first row, so cells or heights could replace each other.
