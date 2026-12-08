---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

Screen and PNG columns take Excel for Mac 16.115.3's widths, and numbers fit by its digit count, so General numbers Excel fits no longer show `#####`; images may widen, oversized ranges return the existing error. Drags round to whole points. New: `GridMeta.columnDigitPt`, `NumberFormatLayout.fit`. Print unchanged.
