---
'@betteroffice/rust-crates': minor
---

**Breaking:** In the XLSX crates, `Sheet` gains `data_validation_edits`, and `Op`, `OpError` and `EditOperation` gain data validation variants. Add the field where you list all of them, and an arm where you match without a wildcard.
