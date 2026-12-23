---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/agents': patch
'@betteroffice/rust-crates': patch
---

Deleting a plain paragraph between a simple table and a paragraph keeps untouched DOCX content such as text boxes, if nothing else in the body changed. Excluded: bodies with comments, tracked changes, notes, vertically merged cells, nested tables or content controls (automatic tables of contents).
