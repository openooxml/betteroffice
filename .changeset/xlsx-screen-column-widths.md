---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

Columns draw at the width Excel prints them, so a number that fits its column in Excel no longer shows as `#####`. A dragged column keeps the dragged width, rounded to a whole point.
