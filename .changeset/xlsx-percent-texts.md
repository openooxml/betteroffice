---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Formulas read a text with many percent signs, such as `5%%`, in one pass. The results stay the same.
