---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

A hyperlink cell draws in its own font and rich text, as Excel does; an empty cell's link label keeps link style. `setHyperlink` does not style the cell: for Excel's inserted-link look, apply `patchRangeStyle` with link colour and underline in the same `applyOps` call.
