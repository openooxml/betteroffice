---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX filters characters XML cannot represent from new text and saved modifier names, preserving source characters during replacements. Agent and CLI proposals now reject U+FFFE and U+FFFF in replacement text.
