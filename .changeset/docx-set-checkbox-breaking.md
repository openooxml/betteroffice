---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-edit`, `ControlValue` gains the variant `Checkbox { checked }`, so a `match` without a wildcard needs a new arm.
