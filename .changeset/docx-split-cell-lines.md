---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Stop including hidden text from adjoining pages in split table rows. Use the measured line positions to decide which lines belong to each fragment, including lines that remain partially visible.
