---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX lines set in a font that is not available now take that font's exact line height from its substitute, so document grid rows match Word more closely.
