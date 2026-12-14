---
"@betteroffice/xlsx": minor
"@betteroffice/xlsx-react": minor
"@betteroffice/xlsx-native": minor
"@betteroffice/agents": minor
"@betteroffice/python-xlsx": minor
"@betteroffice/rust-crates": minor
---

`readCells` returns each cell’s editable `input` when you opt in with `include: ["input"]`. Rust code constructing `CellRead` or `ReadRequest` with struct literals must set the new `input` or `include` field, respectively.

**Breaking:** In `betteroffice-xlsx`, add `include: vec![]` to `ReadRequest` and `input: None` to `CellRead` literals.
