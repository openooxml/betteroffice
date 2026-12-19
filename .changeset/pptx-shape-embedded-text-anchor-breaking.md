---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-pptx-edit` and `betteroffice-pptx`, add `text_anchor` to `ShapeDraft` and `ShapeSnapshot`, and `stroke`, `text`, `style`, `text_anchor`, `autofit`, `text_insets` to `PresetShapeDraft`; in `betteroffice-pptx-parse`, add `text_anchor` to `ShapeAdd`. Unknown JSON fields on `ShapeDraft`, `PresetShapeDraft`, and `ShapeStroke` are rejected.
