---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

A workbook whose structure is locked keeps its sheets: adding, deleting, moving and renaming them is refused with a message, for people and for programs. An agent's `applyEdits` batch can write through the lock with `protectedSheets: "allow"`.
