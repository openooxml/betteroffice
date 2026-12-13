---
'@betteroffice/rust-crates': patch
---

Reading a package now reserves each part's buffer from its declared uncompressed size instead of growing it incrementally, removing repeated reallocations and copies per part.
