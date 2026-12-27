---
'@betteroffice/rust-crates': minor
'@betteroffice/agents': minor
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/python-docx': minor
---

Add `blockMarkers`, on by default, to Word Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_docx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `MarkdownOptions` or `PageMarkdownOptions` must add `block_markers`.
