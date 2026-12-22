---
'@betteroffice/rust-crates': minor
'@betteroffice/pptx': minor
'@betteroffice/pptx-native': minor
'@betteroffice/python-pptx': minor
---

PowerPoint Markdown exports now count the returned Markdown text toward `maxBytes` (`max_bytes` in Python and Rust). By default, truncated tables keep complete rows and preserve their pipe or HTML format.
