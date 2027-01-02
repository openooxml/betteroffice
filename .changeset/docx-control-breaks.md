---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

In the DOCX editor and with `saveYrsDocx`, page and column breaks of a content control are saved like those of the text: a deleted one is gone from the file, the others stay between their words when lines beside them are edited, joined or split.
