---
'@betteroffice/docx': patch
---

Saving after an edit no longer writes a paragraph style's left and right indent as direct formatting on paragraphs the save rewrites, so they keep following their style; an indent edited to zero is now kept.
