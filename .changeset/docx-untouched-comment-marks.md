---
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Saving DOCX edits keeps the comment marks of paragraphs nobody edited, even when the comment is missing or its ID has leading zeros. Such a paragraph no longer blocks saving an edit elsewhere.
