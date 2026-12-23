---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-pptx-edit`, `ExportRunKind` of the structured export gains `Equation { latex, text, display }`; `Text` and `Field` gain `display_text`. Add an arm for `Equation`, set `display_text: None` when you build a run, and use `..` when you match one.
