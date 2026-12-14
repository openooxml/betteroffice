---
'@betteroffice/pptx-react': minor
'@betteroffice/pptx': minor
---

`PptxEditor` accepts `fontSource`, `fontLoading` and `FontDefinition` entries in `fonts`, now optional. Deprecates `defaultFonts`, `loadFontFace` and `fonts` entries with `bytes` or `face`. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.

**Breaking:** `fonts` is now optional, so read it with `props.fonts ?? []`.
