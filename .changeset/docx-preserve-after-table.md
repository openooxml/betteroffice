---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/agents': patch
'@betteroffice/rust-crates': patch
---

Deleting a plain paragraph after a simple table now keeps untouched DOCX content such as text boxes, if nothing else in the body changed. Not covered: bodies with comments, tracked changes, notes, vertically merged cells, nested tables or content controls (automatic tables of contents).
