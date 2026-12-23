---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/docx-react': patch
'@betteroffice/agents': patch
'@betteroffice/rust-crates': patch
---

Deleting a plain paragraph between a table and another plain paragraph now preserves floating text boxes and other untouched content when it’s the only change to the DOCX body.
