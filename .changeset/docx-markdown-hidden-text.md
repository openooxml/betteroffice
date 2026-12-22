---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Markdown exported from DOCX now leaves out text that is hidden in Word, with one note that says so. The structured export keeps it, marked as hidden, and rendering an already exported structure still prints it.
