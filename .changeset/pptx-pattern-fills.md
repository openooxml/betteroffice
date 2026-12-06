---
'@betteroffice/pptx': minor
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

Shapes with a light upward, light downward or wide upward diagonal pattern fill now draw the hatch, through the new `PatternFill` type and `ShapeFill.pattern` field. Other presets, translucent or unresolved colours, connectors, multi-path shapes and slide backgrounds keep their previous rendering.
