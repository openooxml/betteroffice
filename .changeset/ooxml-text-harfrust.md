---
'@betteroffice/rust-crates': patch
---

Shapes text through harfrust 0.16.2 instead of rustybuzz in `ooxml-text`, so every text-bearing crate uses one font stack and repeated runs reuse a compiled shaping plan.
