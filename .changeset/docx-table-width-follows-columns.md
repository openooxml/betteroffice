---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Inserting or deleting a column in a DOCX table with a fixed total width now changes that total with it, as Word does, so the other columns keep their width. A column width set in a merged cell applies to each of its columns.
