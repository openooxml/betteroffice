---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX paragraphs containing only a page break no longer add a blank page when a single line fits but extra automatic line spacing or space before the break does not.
