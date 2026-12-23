---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Markdown exported from DOCX leaves out text hidden in Word and says so in a note. An open document prints it again once changed. The structured export still marks it as hidden, and rendering an exported structure still prints it.
