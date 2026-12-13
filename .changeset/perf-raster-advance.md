---
'@betteroffice/rust-crates': patch
---

Painted text runs shape each segment once instead of twice, removing a redundant shaping pass per cell. Rendered output is unchanged.
