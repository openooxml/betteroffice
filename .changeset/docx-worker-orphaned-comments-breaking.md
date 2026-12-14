---
'@betteroffice/docx-react': patch
---

**Breaking:** In worker editors with uncontrolled comments, `onCommentDelete` now fires for the thread root when its anchor disappears, so confirm permanent deletion with `readReview()` before deleting stored comments because undo can restore the thread.
