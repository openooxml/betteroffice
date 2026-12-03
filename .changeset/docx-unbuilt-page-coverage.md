---
"@betteroffice/docx-react": patch
---

The worker DOCX editor announces unbuilt page ranges to screen readers while their text is still loading, and loads that text within a bounded time on a busy main thread instead of waiting for idle time without limit.
