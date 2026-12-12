---
'@betteroffice/xlsx-native': patch
---

On the native engine, `renderPng` now draws WOFF2 faces passed in `fonts`, within the same size limits, and `decodeFontFace` accepts `'woff2'`. A WOFF2 face that cannot be decoded still fails with `font-unavailable`.
