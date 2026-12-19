---
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/pptx-native': minor
'@betteroffice/python-docx': minor
'@betteroffice/python-pptx': minor
'@betteroffice/rust-crates': minor
---

Native, Python, and default Rust saves now write a PNG fallback beside inserted SVG pictures with an `asvg:svgBlip` extension (opt-in via `svg-fallback` on parser crates, off in WASM). Adds `ooxml_raster::svg::render_png` and preserves `Image.svgRelationshipId` in DOCX.
