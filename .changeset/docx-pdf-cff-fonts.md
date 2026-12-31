---
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Word PDF exports now embed only the glyphs they use from supported CID-keyed CFF fonts by default. This reduces file sizes for documents with Chinese, Japanese or Korean text.
