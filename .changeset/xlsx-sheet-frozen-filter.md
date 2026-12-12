---
"@betteroffice/xlsx": minor
"@betteroffice/xlsx-react": minor
"@betteroffice/agents": minor
"@betteroffice/rust-crates": minor
---

Sheet entries from the async `readCells` now carry `frozen` row and column counts and the `autoFilter` range, matching `sheetInfo()`. Rust `SheetEntry` literals must set `frozen` and `auto_filter`.
