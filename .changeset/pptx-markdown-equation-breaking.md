---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-pptx-edit` (re-exported by `betteroffice-pptx`), `ExportRunKind` gains `Equation { latex, text, display }`, which needs an arm where you match without a wildcard. `Text` and `Field` gain `display_text`: `None` when you build them, `..` when you match their fields.
