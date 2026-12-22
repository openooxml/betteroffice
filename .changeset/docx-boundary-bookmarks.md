---
'@betteroffice/rust-crates': patch
---

In Rust, `EditingDoc::save_docx` can now save when your only edit inserts plain text at the start or middle of a one-run paragraph with one bookmark around it or collapsed at its start, or deletes all its text.
