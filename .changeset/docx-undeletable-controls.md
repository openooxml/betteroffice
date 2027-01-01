---
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/docx-react': minor
'@betteroffice/rust-crates': minor
---

**Breaking:** A deletion over a content control that is locked against deletion is refused whole with `locked-target`, as in Word, at every depth and for table rows, columns and tables. The text around it is kept.
