---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

In DOCX sections with a line grid, body text with “At least” or automatic line spacing now occupies the same number of whole grid rows per line as in Word, so pages break closer to where Word breaks them.
