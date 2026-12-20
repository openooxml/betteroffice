---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Merged worksheet cells stay painted with their own fill, borders and text when their top-left cell scrolls out of view, also in frozen rows and columns. A conditional format on that cell shows again once it is back in view.
