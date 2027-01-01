---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

In Word documents, undoing after Delete was held over several line ends gives each line back with its heading, alignment and spacing for everybody in the document. Each Undo brings back one line.
