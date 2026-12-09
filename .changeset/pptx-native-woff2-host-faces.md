---
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
---

The native and Python presentation packages now accept standard WOFF2 faces in `registerFont`, `registerFallbackFont`, the open's `fonts` and `fallbackFonts`, and PNG export fonts, instead of failing with a font parse error.
