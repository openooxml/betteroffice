---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

A sheet opens at its saved `topLeftCell`, freezing from there, at its `zoomScale` in the worker editor unless `initialZoom` is set, and a changed pane saves each view to match; range PNG export and print are unchanged. Sheet info gains `zoomScale`; `GridMeta` gains `frozenRowStart`/`frozenColStart`.
