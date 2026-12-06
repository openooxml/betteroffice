---
'@betteroffice/pptx': minor
'@betteroffice/docx': minor
'@betteroffice/rust-crates': minor
---

Single-path shapes with a light upward, light downward or wide upward diagonal pattern fill in two resolved opaque colours now draw the hatch, through the new `PatternFill` type and `ShapeFill.pattern` field; equal colours draw solid. Other shapes and slide backgrounds keep their previous rendering.
