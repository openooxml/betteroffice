---
'@betteroffice/rust-crates': minor
---

**Breaking:** `betteroffice-docx-layout` drops 20 contract structures that nothing read, and six fields that had no effect: `wrap_polygon` of `ImageRun` and `ImageAnchor`, `style_cascade` of `TableBlock`, `control_state` of `SdtGroup`, and the header and footer content heights of `LayoutOptions`.
