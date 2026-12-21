---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Exporting a sheet with a very large merged range to PNG now uses memory in proportion to the image size and no longer aborts the process.
