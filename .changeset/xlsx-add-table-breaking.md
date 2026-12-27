---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-xlsx-ops`, add a wildcard arm to exhaustive `Op` matches (also exported by `betteroffice-xlsx`) for the new `AddTable`, and an `OpError::InvalidTable` arm to exhaustive `OpError` matches.
