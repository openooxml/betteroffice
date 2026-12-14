---
"@betteroffice/xlsx": minor
"@betteroffice/rust-crates": minor
---

Adds conditional-format and defined-name steps to `applyEdits` and `validateEdits`. The `addConditionalFormat` receipt includes the committed `ruleId`, which can be passed to `removeConditionalFormat`.

**Breaking:** Some `XlsxEditStep` variants lack `target`, so check `'target' in step` before reading `step.target`.
