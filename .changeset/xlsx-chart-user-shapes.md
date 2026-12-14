---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

Charts now draw the text boxes and shapes their `c:userShapes` part lays over them, such as quadrant labels on a scatter or bubble chart.

**Breaking:** In `betteroffice-drawingml`, add `user_shapes` to `ChartSpace` and `PlotChart` literals or use `..Default::default()` for charts without shapes.
