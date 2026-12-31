---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/fonts': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

When a font is missing, DOCX layout and rendering use the alternate names in the document's font table, then Calibri or Cambria for condensed faces. Supplied faces and metric-compatible stand-ins stay, and Aptos Narrow uses a supplied Calibri.
