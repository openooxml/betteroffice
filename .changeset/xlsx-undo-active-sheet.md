---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

Removing the active sheet through `applyOps` now activates the next visible sheet, as `applyEdits` does, and undo makes the removed sheet active again. Removing a sheet, or redoing the removal, no longer activates a hidden sheet while a visible one exists.
