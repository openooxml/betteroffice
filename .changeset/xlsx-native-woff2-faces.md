---
'@betteroffice/xlsx-native': patch
---

`renderPng` on the native engine now draws WOFF2 faces passed in `fonts`, as the browser does: they are decoded within the same size limits, and a WOFF2 face that cannot be decoded still fails with `font-unavailable`.
