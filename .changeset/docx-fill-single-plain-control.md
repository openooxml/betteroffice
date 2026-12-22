---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': minor
---

Filling an unlocked inline plain text control now keeps the rest of its paragraph as it was, when it is the paragraph's only control and change, shows no placeholder and holds one run of text. Rust code constructing `ParagraphPatchV1` by literal must now set `control_text`.
