---
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Native saves now accept a plain text change in one paragraph before the comments or in the paragraph that ends a section, whose break stays, and a comparison of documents with comments where nothing is lost. Other edits beside comments are still refused.
