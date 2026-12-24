---
'@betteroffice/rust-crates': minor
---

**Breaking:** the PowerPoint enums `ShapeWrite`, `EditStep` and `ProposalEdit` have variants for grouping, `ShapePatch` and `ShapeSnapshot` have new fields, and `SlideWrite::Add` takes a list of `ShapeWrite`. Update matches and struct literals.
