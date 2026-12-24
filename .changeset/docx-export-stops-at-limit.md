---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Exports of long Word files stop loading the document at `maxBlocks`, so an export that ends there takes less time and memory. A file that failed only because of content after the limit now usually exports its start.
