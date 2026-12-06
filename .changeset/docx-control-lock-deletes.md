---
'@betteroffice/agents': patch
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

Deleting text now keeps a content control locked against deletion, as Word does, and `deleteParagraphs` deletes a paragraph that holds an unlocked inline content control instead of refusing it.
