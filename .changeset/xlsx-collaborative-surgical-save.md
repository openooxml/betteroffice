---
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
---

Saving after a collaborative update, undo, redo or snapshot restore now changes only the edited cells, keeping shared strings and row attributes such as `spans` and `x14ac:dyDescent` on the rest of the sheet.
