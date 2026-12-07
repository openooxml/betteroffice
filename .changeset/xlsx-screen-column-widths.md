---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

Screen and PNG columns draw at Excel for Mac's width, so Calibri 11 numbers Excel fits no longer show `#####`; images can be wider and oversized ranges return the existing error. Dragged widths round to whole points; new `GridMeta.columnDigitPt` names the digit. Print is unchanged.
