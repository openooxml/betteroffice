---
'@betteroffice/rust-crates': minor
---

**Breaking:** Pictures, shapes and scenes in the public types of `betteroffice-docx-layout`, among them `ShapeBlock`, `ImageBlock`, `ImageRun` and `DocAttrs`, are typed records instead of `serde_json::Value`.
