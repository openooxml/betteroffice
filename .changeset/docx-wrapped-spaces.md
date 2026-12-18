---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Justified, distributed, centered and right-aligned DOCX text now ignores a single trailing space when aligning left-to-right lines that wrap or end at a manual break. The space stays selectable without extending text decorations.
