---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX files whose Transitional `w:styles` part defines no paragraph defaults now use Word's default spacing of 8 pt after each paragraph and 1.16 line spacing.
