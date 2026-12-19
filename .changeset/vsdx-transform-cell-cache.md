---
'@betteroffice/rust-crates': patch
---

VSDX page layout caches evaluated transform cells per shape, so scene transforms, bounds and layout no longer parse and evaluate the same formulas repeatedly.
