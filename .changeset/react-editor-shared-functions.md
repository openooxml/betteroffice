---
'@betteroffice/docx-react': minor
'@betteroffice/xlsx-react': minor
'@betteroffice/pptx-react': minor
---

The three React editors share more of one API: `ref` and `onReady` with a cleanup function, `collaboration.presence`, `flushPendingInput()`, `version()`, `clearSelection()`, `readPositionAtPoint()`, `proposeChanges()` and `readProposals()` work the same way in Word, Excel and PowerPoint. `PptxEditor` also gets `renderPng()`, `mediaBytes()` and the types `PptxProposalRequest` and `PptxProposalResult`.
