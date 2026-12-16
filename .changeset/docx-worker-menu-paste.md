---
"@betteroffice/docx-react": patch
---

Paste and Paste as plain text from the worker editor's context menu now apply in order with typing at the current selection. A paste that cannot be applied shows the paste-failed notice and reaches `onError` instead of doing nothing.
