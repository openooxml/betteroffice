---
'@betteroffice/rust-crates': patch
---

xlsx-calc now uses hashbrown's maps for its dependency graph and folds sheet, name and table lookups into a stack buffer, dropping one heap allocation per sheet reference.
