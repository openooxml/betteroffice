---
'@betteroffice/rust-crates': minor
---

**Breaking:** `LineDraft` in the PowerPoint crates has the new public fields `from_side`, `to_side`, `detour` and `adjust_values`. Struct literals can end in `..LineDraft::default()`, which draws the same line as before.
