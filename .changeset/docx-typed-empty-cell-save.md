---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Text typed into an empty table cell now saves when the cell's paragraph inherits run formatting from its paragraph or table style or the document defaults, including bold or italic with the complex-script twin, instead of being refused. Text typed into an empty paragraph under such a style no longer gets an explicit complex-script bold or italic off.
