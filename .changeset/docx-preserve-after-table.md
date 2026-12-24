---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/agents': patch
'@betteroffice/rust-crates': patch
---

Deleting a plain paragraph between a simple table and another plain paragraph keeps untouched content such as text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, vertically merged cells, nested tables or content controls.
