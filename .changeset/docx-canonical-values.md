---
'@betteroffice/rust-crates': minor
---

**Breaking:** `CanonicalItem` of `betteroffice-docx-edit` holds its values as `JsonValue`, a plain enum exported by the crate, instead of `serde_json::Value`. `to_string()` gives their JSON text.
