---
'@betteroffice/docx-react': patch
'@betteroffice/docx': patch
'@betteroffice/fonts': patch
---

`fontSource.bundled.baseUrl` loads versioned document font packs and reports missing files through `onError`. Worker requests for slices from that root reject redirects.
