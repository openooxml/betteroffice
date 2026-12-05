---
"@betteroffice/docx": patch
"@betteroffice/docx-native": patch
"@betteroffice/python-docx": patch
"@betteroffice/rust-crates": patch
---

Uses the document's `w:defaultTabStop` value as the implicit tab grid interval instead of hardcoding 720 twips, falling back to 720 twips when absent or out of range.
