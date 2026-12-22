---
'@betteroffice/rust-crates': patch
---

The Rust `betteroffice-docx` crate now refuses batch edits and attempts to accept or reject changes in a paragraph whose mark carries a tracked formatting change. Edits that remove the mark itself are still allowed.
