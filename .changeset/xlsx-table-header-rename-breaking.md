---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-xlsx-ops`, add a wildcard arm to exhaustive `Op` matches and an `OpError::TableHeaderUnsupported` arm to exhaustive `OpError` matches.

**Breaking:** In `betteroffice-xlsx-calc`, extend exhaustive `TokKind` matches with `ThreeDRef`, `ExternalRef` and `Intersection`.

**Breaking:** `TokKind::TableRef` gains `sheet: Option<String>`, so use `sheet: None` for unqualified references or `..` in patterns.
