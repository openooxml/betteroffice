---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

A Word header is saved with its text watermark once, as the file draws it, after you type in the header and with `repackDocx` and `createDocx`. Changing or removing a watermark made with Word's Watermark command replaces or removes that drawing.
