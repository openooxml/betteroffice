---
'@betteroffice/rust-crates': minor
---

Fixes `EditingDoc` panicking on `wasm32-unknown-unknown` without the `wasm` feature. Adds `EditingDoc::open_with` and `OpenEntropy::Seeded`, so one seed gives the same session on every target.
