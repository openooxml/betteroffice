---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

When a DOCX export reaches `maxBlocks` or `maxBytes` inside a top-level table, it now returns the complete rows that fit instead of leaving the whole table out. `truncated` is set as before.
