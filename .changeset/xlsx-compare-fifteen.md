---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`=`, `<>`, `<`, `<=`, `>` and `>=` compare two numbers at fifteen significant digits, as Excel does: `=0.1*3=0.3` is `TRUE`.
