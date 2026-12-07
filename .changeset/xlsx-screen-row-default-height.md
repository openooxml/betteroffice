---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

On screen and in PNG export, a row with no stored height keeps a positive declared `defaultRowHeight` of at most 409.5 pt when its content is shorter, and stored heights are no longer rescaled by a refitted default. Print is unchanged.
