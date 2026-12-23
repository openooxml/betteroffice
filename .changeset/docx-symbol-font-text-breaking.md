---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-edit` (re-exported by `betteroffice-docx`), `InlineKind::Text` of the structured export gains `display_text`. Add `display_text: None` when you build it and `..` when you match its fields.
