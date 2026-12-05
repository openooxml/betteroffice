---
'@betteroffice/xlsx': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': patch
---

Inserting or deleting rows and columns now moves comments, notes and data validations with their cells, dropping those on deleted cells, and a protected sheet refuses these edits unless its protection allows them, as Excel does.
