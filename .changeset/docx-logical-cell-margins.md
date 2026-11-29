---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Saving after an edit now keeps cell and table margins written as `w:start` and `w:end`, so cells keep their padding, including in right-to-left tables.
