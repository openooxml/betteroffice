---
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

Pasted text keeps its quotation marks: a formula such as `=IF(A1>0,"yes","no")` works after pasting, and lines such as `5" nail` stay in their own cells.
