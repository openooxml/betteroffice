---
'@betteroffice/docx': patch
'@betteroffice/pptx': patch
'@betteroffice/rust-crates': minor
---

The document and presentation engines' font decoder accepts standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2` behind the `woff2` feature; exhaustive matches on `Codec` need the new variant.
