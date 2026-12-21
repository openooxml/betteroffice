---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX now drops characters XML cannot represent from typed, pasted and replacement text, so pasting form feeds no longer disrupts saving or caret placement. Saved modifier names also omit these characters.
