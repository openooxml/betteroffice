---
'@betteroffice/pptx-react': patch
---

The PowerPoint editor now calls `onError` once with a `PptxCommandRefusedError` when the worker refuses a speaker notes edit.
