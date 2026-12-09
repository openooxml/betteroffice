---
'@betteroffice/docx-react': minor
'@betteroffice/docx': minor
---

`DocxEditor` accepts `fontSource`, `fontLoading` and `fonts` on the worker route. Deprecates `measurementFontProvider`, `preloadFontScripts`, `configureDefaultFonts` and string `fonts` weights. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.
