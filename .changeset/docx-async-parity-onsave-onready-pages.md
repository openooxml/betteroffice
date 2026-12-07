---
"@betteroffice/docx-react": patch
"@betteroffice/docx": patch
---

The in-thread editor calls `onReady` after the full document first paints and supports toggling table gridlines. Worker scrolling waits for the requested page to lay out. Saves no longer carry over an earlier save’s report.
