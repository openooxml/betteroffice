---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

Removing the active sheet through `applyOps` now activates the nearest visible sheet, as `applyEdits` does. Undo brings the removed sheet back as the active one, and redo returns to the sheet that was active before the undo.
