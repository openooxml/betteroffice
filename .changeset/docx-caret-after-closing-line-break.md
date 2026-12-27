---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

The DOCX editor shows the caret on the empty line after a line break that ends a paragraph. A click there puts the caret on that line instead of at the start of the paragraph, and Arrow Down leaves the line.
