---
'@betteroffice/pptx-react': patch
---

The presentation editor now accepts WOFF2 faces in its `fonts` option, as `data` or `src`. A WOFF2 face that cannot be decoded reports a `FontOptionsError`, except an on-demand `src` face, which falls back with a warning.
