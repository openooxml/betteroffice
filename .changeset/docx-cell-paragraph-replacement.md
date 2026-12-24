---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/rust-crates': patch
---

Replacing a table cell's only paragraph with simply formatted text keeps untouched content like text boxes, if nothing else in the body changed. Excluded: tables inside fields; bodies with comments, tracked changes, notes, equations, content controls, merged cells, nested tables. Rust: `SplicedPart`, `S13SplicedPart` gain `replaced`.
