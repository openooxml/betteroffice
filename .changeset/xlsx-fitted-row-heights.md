---
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
---

Rows grown to fit wrapped text save their height without marking it custom, so Excel shows every line.
