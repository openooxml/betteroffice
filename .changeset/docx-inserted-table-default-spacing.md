---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Tables inserted into an opened DOCX file now use the document's default paragraph spacing immediately, so rows keep their height after saving and reopening.
