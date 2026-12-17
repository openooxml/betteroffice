---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Justified Latin text in documents saved for Word 2010 or earlier compatibility no longer squeezes word spacing when a line contains a currency symbol such as €, so those lines break where Word breaks them.
