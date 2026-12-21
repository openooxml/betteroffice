---
'@betteroffice/agents': patch
'@betteroffice/cli': patch
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Typed, pasted and replacement text in DOCX now loses characters XML cannot hold, such as form feeds, unless the replaced text already has some. A vertical tab still splits a paste or is refused. DOCX agent edits and CLI `replace` refuse U+FFFE and U+FFFF.
