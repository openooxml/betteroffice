---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

In tables with cells merged downwards, a new column width, row height or cell color no longer makes the saved file replace the lower cells' own borders and settings with the upper cell's. A bottom line under a merged cell stays, for example.
