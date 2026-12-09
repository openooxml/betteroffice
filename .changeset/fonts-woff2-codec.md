---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/python-pptx': patch
'@betteroffice/python-vsdx': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': minor
---

The document and presentation engines (WebAssembly and native) and the Python packages decode standard WOFF2 faces. In Rust, `betteroffice-fonts` gains `Codec::Woff2`, so exhaustive matches on `Codec` need the new variant; decoding it needs the opt-in `woff2` feature.
