---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Native saves now keep comments when plain text changes in one paragraph before them, or in selected paragraphs outside their ranges. A plain text edit in the paragraph that ends a section keeps the break. Other edits beside comments are still refused.
