---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-edit` (re-exported by `betteroffice-docx`), `InlineKind` of the structured export gains `Equation { latex, text, display }`. Add an arm for it where you match without a wildcard.
