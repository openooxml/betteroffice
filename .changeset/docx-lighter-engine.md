---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

The Word engine is about 0.5 MB smaller. The functions that write one part of a document as XML now share their reading code with a save. What they write stays the same.
