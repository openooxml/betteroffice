---
'@betteroffice/docx-react': patch
---

With fontLoading 'preload', a WOFF2 face passed in the editor's fonts prop (as data or src) is now decoded before measurement, so text measures with its own glyphs; an undecodable one reports a FontOptionsError.
