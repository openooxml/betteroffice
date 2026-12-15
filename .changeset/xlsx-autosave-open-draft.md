---
'@betteroffice/xlsx-react': patch
---

Sheets autosave now waits while a cell or formula-bar edit or an input-method composition is open, so an unfinished entry is never saved and Escape still reverts it. It saves once the edit is committed or cancelled.
