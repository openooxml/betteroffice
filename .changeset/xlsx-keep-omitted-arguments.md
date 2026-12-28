---
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Inserting or deleting rows and columns, and moving a range, keep an argument left out of a formula: OFFSET(A1,,2) no longer turns into OFFSET(A2,"",2), which shows #VALUE!.
