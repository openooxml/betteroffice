---
'@betteroffice/rust-crates': minor
---

**Breaking:** Struct literals need new fields. `betteroffice-docx-layout`: `PlacedTable` `cell_paths: Vec::new()`, `ImageRun` `deleted_math: false`; `LineBreakRun`, `ShapeBlock`, `ChartBlock` `is_deletion: false`. `betteroffice-docx-parse` `Chart` and `betteroffice-drawingml` `ChartSpace` (also in `betteroffice-pptx-parse`): `omitted_series: 0`, `omitted_points: 0`.
