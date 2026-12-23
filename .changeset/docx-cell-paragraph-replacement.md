---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/rust-crates': patch
---

Replacing the only paragraph in a simple table cell now preserves untouched text boxes, their fallback copies and proofing settings, and Rust callers using `SplicedPart` or `S13SplicedPart` literals must supply `replaced` (empty by default).
