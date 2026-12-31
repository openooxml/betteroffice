---
'@betteroffice/xlsx-react': patch
---

The in-page editor, which browsers without `OffscreenCanvas` also get, reads `fontSource`, `fontLoading`, `fonts` and the `configureFonts` defaults like the default editor. Bold or italic text in a font from `fonts` asks no font service.
