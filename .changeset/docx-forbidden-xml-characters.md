---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

DOCX drops characters XML 1.0 cannot represent from typing, rich or plain paste, saved modifier names and replacement text unless the replaced text contains such characters. Agent proposals and the CLI `replace` command reject U+FFFE and U+FFFF in replacement text.
