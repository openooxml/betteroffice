---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

New links in a DOCX without a Hyperlink character style take Word's Hyperlink style, which saving adds to the styles part, so Word shows them as links.
