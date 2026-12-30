---
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/rust-crates': patch
---

A shared presentation in which an undo in an earlier version left a shape without position or size opens again. The shape stays where it was, and editors of this version stay connected. Editors of earlier versions must be updated to come back.
