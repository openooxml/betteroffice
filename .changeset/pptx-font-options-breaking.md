---
'@betteroffice/pptx-react': minor
---

**Breaking:** `PptxEditor`’s `fonts` prop is now optional and accepts `FontDefinition` entries, so iterate over `props.fonts ?? []` and check `'bytes' in font` before reading `font.bytes`.
