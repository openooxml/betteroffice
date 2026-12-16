---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Text typed into an empty table cell without direct run formatting now saves when its paragraph inherits run formatting from styles or document defaults. Typing into an empty paragraph under such a style no longer writes a complex-script bold or italic off.
