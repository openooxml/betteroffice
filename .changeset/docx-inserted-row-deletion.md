---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/rust-crates': patch
---

Preserves both reviewers when someone suggests deleting a tracked table row insertion. The row keeps its insertion in `structuralChange` and its deletion in `deletionAfterInsertion`.
