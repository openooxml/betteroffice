---
"@betteroffice/rust-crates": patch
---

xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
instead of copying every event into an owned one, removing a per-event
allocation on the parse and sanitize paths.
