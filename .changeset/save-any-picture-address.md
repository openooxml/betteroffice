---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Documents save with a picture however its `data:` address is written: in capitals, with parameters or percent signs, or without base64 padding. One without readable bytes is left out and named in the save's report.
