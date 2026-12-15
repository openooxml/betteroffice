---
"@betteroffice/docx-react": minor
"@betteroffice/docx": patch
---

Add `readRevisions()` to the editor ref, listing pending tracked changes by revision id with kind, author, date, preview and per-site ranges. `scrollToChange` now also accepts a string revision id.

**Breaking:** `DocxEditorRef` implementers must support string `scrollToChange` IDs and add `readDocument`, `readRevisions`, `readReview`, `blur` and `scrollToRange`.
