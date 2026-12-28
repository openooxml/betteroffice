---
'@betteroffice/fonts': patch
---

A bundled font served from your own server that stops arriving no longer keeps a document waiting for ever. When no font data arrives for two minutes, the download fails, and text normally uses a stand-in. A download that keeps moving is never ended.
