---
'@betteroffice/rust-crates': patch
---

In the Rust `betteroffice-docx` crate, `Document` now refuses a batch edit, accept or reject in a paragraph whose paragraph mark (¶) carries a tracked formatting change, and `EditingDoc::save_docx` returns an error after such an edit. Edits that remove the paragraph mark are still allowed.
