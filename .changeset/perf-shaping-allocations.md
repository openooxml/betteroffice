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

Text shaping no longer allocates per character when preparing a measured run, removing two heap allocations per character on the per-keystroke layout path. Output is unchanged.
