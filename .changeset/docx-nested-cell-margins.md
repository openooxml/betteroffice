---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Account for the outer cell margins of an embedded table when fitting its parent columns. Explicit cell padding overrides the table defaults without adding margins between interior columns.
