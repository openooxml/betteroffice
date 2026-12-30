---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

EndNote citations in DOCX paragraphs you do not edit keep their data when you save. In a paragraph you edit it is still lost, and `structureDropped` now names `w:fldData` and the paragraph if the citation still stands there.
