---
'@betteroffice/docx': patch
'@betteroffice/pptx': patch
'@betteroffice/rust-crates': minor
---

The document and presentation WebAssembly engines decode standard WOFF2 through `decodeFontFace`. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
