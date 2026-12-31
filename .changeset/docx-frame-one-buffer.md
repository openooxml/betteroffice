---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Opening a large DOCX document usually needs less memory for a moment: the header is put in front of the finished page data in the same buffer where there is room.
