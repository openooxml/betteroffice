---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-pptx-parse`, `RunProperties` (re-exported by `betteroffice-pptx`) gains `hyperlink_text_color` and `underline_no_fill`, and `ShapePatch` gains a hidden field for link colours. End struct literals of both in `..Default::default()`.
