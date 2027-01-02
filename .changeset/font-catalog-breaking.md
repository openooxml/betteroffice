---
'@betteroffice/rust-crates': minor
---

**Breaking for Rust users.** Programs that deserialize `Catalog`, `BundledFontFace`, `FontPack`, `LastResortOffice`, `LastResortFamilies`, `WidthMatchedSubstitute` or `WordFamilySubstitute` now need their own `serde::Deserialize` types.
