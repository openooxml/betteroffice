---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

A hyperlink cell with its own font draws in that font and rich text, as Excel does; an empty cell's link label keeps link style. `setHyperlink` leaves the style: for Excel's link look, also apply `patchRangeStyle` (link colour, underline) in one `applyOps` call.
