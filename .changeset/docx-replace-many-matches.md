---
'@betteroffice/docx': minor
'@betteroffice/docx-react': minor
'@betteroffice/docx-i18n': minor
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': minor
---

"Replace All" in the DOCX editor replaces up to 10,000 matches at once, as one undo step, and goes through tracked changes as Word does. The dialog counts the matches in locked text, which stay as they are. **Breaking:** `LocaleStrings` gains one required key.
