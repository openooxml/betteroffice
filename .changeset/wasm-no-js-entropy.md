---
'@betteroffice/rust-crates': patch
---

Fixes `EditingDoc` panicking when opening DOCX on `wasm32-unknown-unknown` without the `wasm` feature. Ambient openings use the package digest to distinguish session IDs and version tokens for different documents across fresh instances.
