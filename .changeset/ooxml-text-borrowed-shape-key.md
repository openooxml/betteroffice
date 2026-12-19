---
'@betteroffice/rust-crates': patch
---

Shaping cache probes borrow the run text, features, language and context instead of allocating an owned key on every lookup.
