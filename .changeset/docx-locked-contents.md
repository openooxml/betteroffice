---
'@betteroffice/agents': minor
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/docx-react': minor
'@betteroffice/python-docx': minor
'@betteroffice/rust-crates': minor
---

**Breaking:** Writes into the locked contents of a content control are refused with `locked-target` (`EditError` in Python, `PROTECTED_CONTENT` for agents). Formatting a larger selection changes its open text and counts the locked paragraphs in `keptUnchanged`.
