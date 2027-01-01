---
"@betteroffice/xlsx": minor
"@betteroffice/xlsx-react": patch
"@betteroffice/rust-crates": minor
"@betteroffice/python-xlsx": minor
"@betteroffice/xlsx-native": minor
---

**New:** Copy and paste inside a workbook keeps formats and merged cells. The new `applyEdits` step `copyRange` copies a range, also to another sheet; `expect.sourceInputs` states what its source must still show. **Breaking:** `expect.cells` is optional, and Rust's `StepGuard` gains `source_inputs`.
