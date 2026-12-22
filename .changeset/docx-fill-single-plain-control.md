---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': minor
---

Filling an unlocked, inline plain text control with ordinary text now changes only that text in the saved file; run properties, proofing marks and bookmark positions stay. Rust code constructing `ParagraphPatchV1` by literal must now set `control_text`.
