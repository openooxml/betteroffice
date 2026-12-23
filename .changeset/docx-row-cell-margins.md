---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': minor
---

Tables now use the cell margins set for individual rows. A cell's own margins still come first, and the largest top margin in a row still applies to the whole row. Rust code constructing `TableRowFormatting` by literal must now set `cell_margins` (or use `..Default::default()`).
