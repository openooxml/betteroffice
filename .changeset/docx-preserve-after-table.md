---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/agents': patch
'@betteroffice/rust-crates': patch
---

Deleting the plain paragraph between a simple table and another plain paragraph now keeps floating text boxes and other untouched content, if nothing else in the DOCX body changed. Documents with comments, tracked changes, footnotes, endnotes or vertically merged cells are saved as before.
