---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Saving a DOCX after typing beside a field, in a paragraph with a simple field, or a character that repeats its neighbour now rewrites only that text. The rest of the paragraph keeps its source, including field data and formatting the editor does not know.
