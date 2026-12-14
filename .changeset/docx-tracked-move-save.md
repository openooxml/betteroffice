---
"@betteroffice/docx": patch
"@betteroffice/rust-crates": patch
---

A tracked move stays a move when the document is saved after an edit, instead of turning into a deletion and an insertion. Move range starts keep their author and date.

**Breaking:** In `betteroffice-docx-parse`, add `author` and `date` to `RangeStart` literals, using `None` when unknown.
