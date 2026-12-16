---
"@betteroffice/rust-crates": patch
---

Primitive ids in the docx frame delta are hashed from borrowed pieces instead of formatting and cloning a fresh key string for every primitive.
