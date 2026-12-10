---
"@betteroffice/rust-crates": minor
---

`betteroffice-ooxml-pdf` now writes images: valid JPEGs pass through unchanged, other rasters are compressed with an alpha soft mask, repeated images are stored once, and undecodable or oversized images become a grey placeholder with a warning.
