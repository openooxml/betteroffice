---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

On screen and in PNG export, columns draw at Excel's printed width, so numbers that fit in Excel no longer show as `#####`; images can be wider and oversized ranges return the existing error. Dragged widths round to a whole point. Print is unchanged.
