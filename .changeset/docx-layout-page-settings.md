---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-layout`, page borders, watermarks, page numbering, document grids and compatibility flags are structs. One that cannot be read is left out, and the page is drawn without it.
