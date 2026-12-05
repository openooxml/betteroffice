---
"@betteroffice/rust-crates": minor
---

`EditingDoc::save_docx` now writes the tracked insertions and deletions a session suggests in body paragraphs, and accepted or rejected changes, instead of refusing them. Edits to paragraphs that still carry tracked changes from the source document stay refused.
