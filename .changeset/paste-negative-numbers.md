---
"@betteroffice/xlsx-react": patch
---

Negative numbers copied or cut and pasted inside a spreadsheet stay numbers. They used to arrive as text, so formulas such as `SUM` skipped them.
