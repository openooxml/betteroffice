---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/rust-crates': patch
---

Replacing the only paragraph in simple table cells with plain text and simple formatting now preserves untouched text boxes when nothing else changes in the body. Rust callers using `SplicedPart` or `S13SplicedPart` literals must supply `replaced`.
