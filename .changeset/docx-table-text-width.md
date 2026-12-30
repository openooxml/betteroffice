---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

New DOCX tables take the text width of their section, and inserting a column keeps the table within the text width, with the grid summing to the table width.
