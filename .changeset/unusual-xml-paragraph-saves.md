---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

A DOCX save keeps unedited paragraphs byte for byte when the document also holds an XML comment, an element of another namespace, an unprefixed attribute or an unpreserved outer space. Only an edited paragraph that holds one of these is written from the model.
