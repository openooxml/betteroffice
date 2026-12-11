---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX line breaking follows Word: no break after `/`, `?`, `!`, `}` or `|` when a letter, digit or ideograph follows, and a break after a hyphen between a non-space character and an ASCII digit.
