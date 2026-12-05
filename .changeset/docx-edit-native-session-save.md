---
"@betteroffice/rust-crates": minor
---

Adds `EditingDoc::save_docx`, which saves a DOCX editing session natively, keeping untouched parts and paragraphs as their source bytes. Edits it cannot write yet return `SessionSaveError::Unsupported`.
