---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

On screen, rows without stored heights keep positive `defaultRowHeight` values up to 409.5 pt when content fits, and stored heights stay as set. Print is unchanged. PNG export uses stored heights, so images can be taller and oversized ranges return the existing error.
