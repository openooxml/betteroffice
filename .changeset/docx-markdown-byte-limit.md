---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

In a Markdown export of a DOCX, `maxBytes` now counts the Markdown text returned instead of the larger structured JSON behind it, which only has to stay within 64 MiB.
