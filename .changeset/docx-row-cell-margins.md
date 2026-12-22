---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': minor
---

Tables now use the cell margins set for individual rows. A margin set directly on a cell still takes precedence. Rust code constructing `TableRowFormatting` by literal must now set `cell_margins` (or use `..Default::default()`).
