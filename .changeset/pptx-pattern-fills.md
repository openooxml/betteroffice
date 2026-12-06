---
'@betteroffice/pptx': minor
'@betteroffice/docx': minor
'@betteroffice/rust-crates': minor
---

Shapes with a light upward, light downward or wide upward diagonal pattern fill now draw the hatch, through the new `PatternFill` type and `ShapeFill.pattern` field; any preset with two equal opaque colours draws solid. Other cases and slide backgrounds keep their previous rendering.
