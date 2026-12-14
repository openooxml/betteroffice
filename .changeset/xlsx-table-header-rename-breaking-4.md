---
'@betteroffice/xlsx': patch
---

**Breaking:** Renaming a table header is also refused when a conditional format or chart refers to its column, so update those references after the rename or rename outside the workbook.
