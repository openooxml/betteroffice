---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': minor
---

Diagonal lines in DOCX table cells are now painted, and saving keeps them when the borders or shading of the cell change. **Breaking:** `CellBorders` in `betteroffice-docx-layout` gains two public fields.
