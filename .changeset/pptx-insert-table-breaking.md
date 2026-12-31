---
'@betteroffice/rust-crates': minor
---

**Breaking:** `ShapeAdd` in the PowerPoint parser has the new field `table`, and the enums `EditStep` and `ProposalEdit` have the new variant `AddTable`. Add `table: None` to struct literals and an arm where you match without a wildcard.
