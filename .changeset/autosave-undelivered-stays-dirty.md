---
'@betteroffice/docx-react': patch
'@betteroffice/xlsx-react': patch
---

Docs and sheets autosave report `saved` only after `onSave` received the bytes. If `onSave` is absent when a save finishes, the state stays `dirty` and autosave saves again once `onSave` is passed.
