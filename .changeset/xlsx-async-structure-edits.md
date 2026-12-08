---
"@betteroffice/xlsx": minor
"@betteroffice/rust-crates": minor
---

`validateEdits` and `applyEdits` accept row, column, and sheet structure steps by default, one per request, and `addSheet` returns `sheetId`. Steps without a target were added, so code reading `step.target` must narrow on `op` first. The experimental `changed` event gains optional `sheets` and `activeSheet`.
