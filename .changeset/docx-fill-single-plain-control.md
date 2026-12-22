---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': minor
---

Filling an inline plain text control with a single line of ordinary text can now keep the rest of its paragraph as it was; paragraphs with more complex content are still rewritten. Rust code constructing `ParagraphPatchV1` by literal must now set `control_text`.
