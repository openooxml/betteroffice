---
'@betteroffice/rust-crates': patch
---

Pptx raster clips reuse pooled full-surface masks instead of allocating or cloning one per text box, chart and table.
