---
'@betteroffice/rust-crates': patch
---

`ooxml-text`'s typing-echo model reads GSUB/GPOS layout tables through `read-fonts` and derives each character's script with `unicode-script`, dropping its last use of `ttf-parser`'s typed layout API.
