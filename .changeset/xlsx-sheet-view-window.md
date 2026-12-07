---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

A sheet opens at its saved `topLeftCell`, freezing from there, at its `zoomScale` (worker editor, unless `initialZoom`); a changed pane saves views to match. `frozenRows`/`frozenCols` mark the band's end and `GridMeta.frozenRowStart`/`frozenColStart` its start, sheet info gains `zoomScale`, and range PNG export and print are unchanged.
