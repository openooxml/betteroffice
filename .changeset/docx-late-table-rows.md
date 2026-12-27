---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
---

In DOCX table rows that start after skipped grid columns, undo no longer stops the editor from taking further edits, and shading, borders, and row and column commands now act on the cell with the caret instead of the cell to its left.
