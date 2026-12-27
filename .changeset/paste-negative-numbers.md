---
"@betteroffice/xlsx-react": patch
---

Within a workbook, negative numbers now stay numeric after copy and paste in both editors and after cut and paste in the default editor. Previously, they arrived as text and `SUM` skipped them.
