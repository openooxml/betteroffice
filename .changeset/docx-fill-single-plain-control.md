---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': minor
---

Filling a single plain text control with one text run now preserves its original run properties, surrounding proofing marks and bookmark boundaries. Rust code constructing `ParagraphPatchV1` by literal must now set `control_text`.
