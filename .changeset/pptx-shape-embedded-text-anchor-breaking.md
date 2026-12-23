---
'@betteroffice/rust-crates': minor
---

**Breaking:** New public fields in the PowerPoint crates: `text_anchor` on `ShapeDraft`, `ShapeSnapshot` and `ShapeAdd`, and `text`, `style` and `text_anchor` on `PresetShapeDraft`. Set them to `None` in struct literals to keep the previous result.
