---
'@betteroffice/docx-react': patch
---

Merge Formatting now follows Word: bold, italic, underline and strikethrough stay only where they mark a part of the pasted text; text that carries them throughout takes the formatting at the caret. A paste with a table keeps them all.
