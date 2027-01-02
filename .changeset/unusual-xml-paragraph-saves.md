---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

A DOCX save keeps XML comments, processing instructions and elements of other namespaces, also in an edited paragraph, and reports the ones it can't keep. Unedited paragraphs beside them stay byte for byte. The text of a CDATA section is read as text.
