---
'@betteroffice/docx': minor
'@betteroffice/pptx': minor
---

Adds `exportPdf` to the browser (WASM) handles of Word and PowerPoint documents, returning PDF bytes and warnings without the native binding. Browser sessions carry no picture rasterizer, so pictures that need rasterizing are reported in `warnings`.
