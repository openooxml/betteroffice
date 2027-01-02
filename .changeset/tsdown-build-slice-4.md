---
'@betteroffice/agents': patch
'@betteroffice/docx': patch
'@betteroffice/pptx': patch
'@betteroffice/xlsx': patch
---

Build agents, docx, pptx, vsdx, xlsx and the three -native JS bindings with tsdown instead of tsup. Entry names, export lists and the declaration parity between the wasm and native packages match the tsup build.
