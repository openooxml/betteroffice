---
"@betteroffice/pptx-react": minor
"@betteroffice/pptx": patch
---

Adds `isProposalsAvailable`, `anchorCaret`, `resolveCaretAnchor`, `mediaBytes`, `readCommandContent`, `layouts`, and `metafileSvg` to `handleAsync()` in both editor modes by default.

**Breaking:** Implement `addLine` on `PresentationHandle` and `PptxAsyncEditorAccess`, and add `isProposalsAvailable`, `anchorCaret`, `resolveCaretAnchor`, `mediaBytes`, `readCommandContent`, `layouts`, `metafileSvg`, `replaceExportFace`, `renderPng`, `setStoryParagraphs`, `insertParagraphBreak`, `addTextBox`, `addShape`, `addPicture`, `insertText` and `setSlideLayout` to `PptxAsyncEditorAccess`.
