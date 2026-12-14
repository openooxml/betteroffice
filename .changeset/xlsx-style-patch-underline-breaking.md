---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-xlsx-ops`, add `underline` to `StylePatch` literals or use `..Default::default()`, and handle `StyleProperty::Underline` in exhaustive matches.

**Breaking:** Decoding `StylePatch` and `BorderPatch` now rejects unknown fields, so remove them from serialized patches.
