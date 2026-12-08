---
"@betteroffice/xlsx": minor
"@betteroffice/rust-crates": minor
---

`validateEdits` and `applyEdits` support inserting or deleting rows and columns and adding, removing, moving, or renaming sheets by default. Each structure edit occupies its own request, and `addSheet` returns the new `sheetId` in its receipt.
