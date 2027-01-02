---
'@betteroffice/rust-crates': patch
---

The render crate is now built at `opt-level = 3` instead of the size-optimized workspace default, making `xlsx render` about 17% faster on the sample workbook.
