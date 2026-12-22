---
'@betteroffice/rust-crates': patch
---

On native targets, the Rust crate's editing session (`EditingDoc::save_docx`) can now save a single text insertion in a paragraph that also holds an inline picture or a plain text control, instead of refusing it.
