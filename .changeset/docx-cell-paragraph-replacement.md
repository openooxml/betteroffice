---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/rust-crates': patch
---

Replacing the only paragraph in one or more simple table cells can now preserve untouched text boxes when those replacements are the only body changes. Rust callers using `SplicedPart` or `S13SplicedPart` literals must supply `replaced` (empty by default).
