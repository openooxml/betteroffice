---
"@betteroffice/rust-crates": patch
---

The vsdx resolver indexes each page's shape tree once per resolver instead of walking the whole tree on every shape-id lookup.
