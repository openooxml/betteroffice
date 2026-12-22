---
'@betteroffice/rust-crates': minor
'@betteroffice/pptx': minor
'@betteroffice/pptx-native': minor
'@betteroffice/python-pptx': minor
---

PowerPoint Markdown exports now accept `blockMarkers` (`block_markers` in Python and Rust), enabled by default. Turn it off to omit numbered block comments and return empty `anchors` while keeping notices for unsupported content.
