---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Saving after a column, merge, split, width, table property, row order or table deletion change now rewrites only that table. Editable ranges, custom XML and revision ids elsewhere in the part keep their source bytes.
