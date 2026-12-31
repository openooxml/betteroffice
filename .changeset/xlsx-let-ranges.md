---
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

A formula whose range begins or ends in a name of its own `LET` or `LAMBDA`, such as `=LET(last,B2,SUM(A1:last))`, is read when it is typed.
