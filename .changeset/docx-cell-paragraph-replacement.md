---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/rust-crates': patch
---

Replacing a simple table cell's only paragraph with plain text keeps untouched content such as text boxes, if nothing else in the body changed. Excluded: bodies with comments, tracked changes, notes, equations, content controls, merged cells or nested tables. Rust: `SplicedPart` and `S13SplicedPart` gain `replaced`.
