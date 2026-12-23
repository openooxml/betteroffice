---
'@betteroffice/rust-crates': minor
'@betteroffice/agents': minor
'@betteroffice/pptx': minor
'@betteroffice/pptx-react': minor
'@betteroffice/pptx-native': minor
'@betteroffice/python-pptx': minor
---

Add `blockMarkers`, on by default, to PowerPoint Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_pptx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `PptxMarkdownOptions` must add `block_markers`.
