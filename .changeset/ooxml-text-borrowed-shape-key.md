---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/python-pptx': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
---

Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
