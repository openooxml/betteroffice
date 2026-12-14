---
'@betteroffice/rust-crates': patch
---

**Breaking:** In `betteroffice-xlsx-ops`, add `underline` to `StylePatch` literals or use `..Default::default()`, and remove unknown fields from serialized `StylePatch` and `BorderPatch` values because decoding now rejects them.
