---
'@betteroffice/rust-crates': minor
'@betteroffice/pptx': minor
'@betteroffice/pptx-native': minor
'@betteroffice/python-pptx': minor
---

PowerPoint Markdown exports now count the returned Markdown text toward `maxBytes` (`max_bytes` in Python and Rust). A table that does not fit ends after its last complete row or is left out if fewer than two rows fit.
