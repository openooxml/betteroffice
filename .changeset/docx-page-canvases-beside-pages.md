---
'@betteroffice/docx-react': minor
---

In the default Word editor, page canvases now sit beside the page boxes, no longer inside them. Code or tests that look for `.canvas-page canvas` should use `canvas[data-page-index]`; clicks land on `.canvas-page`.
