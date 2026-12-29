---
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
---

Saving keeps a dynamic array formula dynamic when its result changes or its references move. An error value the editor does not calculate, such as `#FIELD!`, stays an error when its cell is formatted or rows and columns are inserted or deleted.
