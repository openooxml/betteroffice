---
'@betteroffice/rust-crates': patch
---

Text shaping no longer allocates per character when preparing a measured run, removing two heap allocations per character on the per-keystroke layout path. Output is unchanged.
