---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-xlsx-ops`, extend exhaustive matches for the new table-column restore operation on `Op` and `OpError::TableHeaderUnsupported`.

**Breaking:** In `betteroffice-xlsx-calc`, extend exhaustive `TokKind` matches with `ThreeDRef`, `ExternalRef` and `Intersection`.

**Breaking:** `TokKind::TableRef` gains `sheet: Option<String>`, so use `sheet: None` for unqualified references or `..` in patterns.
