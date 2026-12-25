---
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/python-docx': minor
'@betteroffice/rust-crates': minor
---

When a Transitional DOCX `w:styles` part omits `w:pPrDefault`, paragraphs can now inherit Word's defaults of 8 pt after each paragraph and approximately 1.16 line spacing. An empty `w:pPrDefault` still leaves spacing unchanged.
