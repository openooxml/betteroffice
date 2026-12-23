---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-edit` (re-exported by `betteroffice-docx`), `ControlValue` gains the variant `Checkbox { checked }`, so a `match` without a wildcard needs a new arm.
