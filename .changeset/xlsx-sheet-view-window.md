---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

A sheet opens at its first `sheetView`'s `topLeftCell`, with a frozen pane's band starting there, and the worker editor opens at its `zoomScale` unless `initialZoom` is set. The sheet info read gains `zoomScale`; `GridMeta` gains `frozenRowStart` and `frozenColStart`.
