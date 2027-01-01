---
'@betteroffice/xlsx-react': patch
---

A workbook opens when a font in `fonts` is damaged or cannot be fetched, or when `fontLoading="preload"` cannot load a pack: `onError` reports it with `recoverable: true`, and the text draws in the other fonts.
