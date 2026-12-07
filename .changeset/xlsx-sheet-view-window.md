---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

A sheet opens at its first `sheetView`'s `topLeftCell`, its frozen band starting there, at its `zoomScale` in the worker editor unless `initialZoom` is set; a changed pane saves each view where its band is drawn. Sheet info gains `zoomScale`; `GridMeta` gains `frozenRowStart` and `frozenColStart`.
