---
'@betteroffice/rust-crates': patch
---

Spreadsheets open when serde_json's `arbitrary_precision` feature is enabled elsewhere in the dependency graph. Stored cell formats previously failed to decode with it.
