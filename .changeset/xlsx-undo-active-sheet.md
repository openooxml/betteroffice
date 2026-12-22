---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

Undoing the removal of the active sheet through `applyOps` now makes that sheet active again, so a save opens on it.
