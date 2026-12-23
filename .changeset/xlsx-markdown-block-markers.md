---
"@betteroffice/rust-crates": minor
"@betteroffice/xlsx": minor
"@betteroffice/xlsx-native": minor
"@betteroffice/python-xlsx": minor
---

Add `blockMarkers` (`block_markers` in Rust and Python's `render_xlsx_markdown`) to Excel Markdown exports. It is on by default; `false` omits the marker comments and leaves `anchors` empty. Rust struct literals of `XlsxMarkdownOptions` must set `block_markers`.
