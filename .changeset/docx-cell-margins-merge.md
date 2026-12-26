---
'@betteroffice/docx': minor
'@betteroffice/rust-crates': minor
---

`setCellTextFormat` (`set_cell_text_format` in `betteroffice-docx-edit`) now merges the sides of `margins` into each cell's own margins instead of replacing them. Send `null` for a side to remove it.
