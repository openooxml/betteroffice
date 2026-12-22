---
'@betteroffice/rust-crates': patch
---

In Rust, `EditingDoc::save_docx` now preserves a single bookmark around a one-run body paragraph or collapsed at its start when you insert plain text at the start or in the middle, or delete all the text.
