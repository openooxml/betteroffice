---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX paragraphs keep tab stops from their styles when local formatting adds or clears a tab at another position. This also holds after a tracked change of the tab stops or of the paragraph style is rejected, which brings the earlier style back.
