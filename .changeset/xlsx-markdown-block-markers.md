---
"@betteroffice/rust-crates": minor
"@betteroffice/xlsx": minor
"@betteroffice/xlsx-native": minor
"@betteroffice/python-xlsx": minor
---

Add `blockMarkers`, on by default, to the Markdown options of Excel exports (`block_markers` in Rust and in Python's `render_xlsx_markdown`); `false` omits the numbered comments and leaves `anchors` empty. Rust literals listing every field of `XlsxMarkdownOptions` must add `block_markers`.
