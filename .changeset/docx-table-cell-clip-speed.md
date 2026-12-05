---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Pages with tall table cells split across pages draw faster: clipped cell content is now dropped in one pass instead of one item at a time. Output is unchanged.
