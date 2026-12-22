---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
---

Delete and Backspace, including word and line deletions, now clear every highlighted cell of a table in the document body in one undo step, leaving the table and its cells in place. Shift+Delete over highlighted cells copies them.
