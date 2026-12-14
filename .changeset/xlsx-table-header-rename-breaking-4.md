---
'@betteroffice/rust-crates': patch
---

**Breaking:** `TokKind::TableRef` gains `sheet: Option<String>`, so use `sheet: None` for unqualified references or `..` in patterns.
